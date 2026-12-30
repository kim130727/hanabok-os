import {resolveRelTarget} from "./ooxmlPackage.js";
import {W,attr,child,children,on,set,text,val} from "./docxTableXml";
import {fieldDocument} from "./docxFieldXml";
import {parse,addWordPart} from "./docxSettingsXml";
import {languageTag} from "./docxTypography";
import {boundaries} from "./docxComments";
import {correct,type Paragraph,type Preferences,type Span} from "./docxLanguage";
import type {Properties} from "./documentProperties";

const rels="word/_rels/document.xml.rels";
const relNS="http://schemas.openxmlformats.org/package/2006/relationships";
const runOrder="rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");
const encode=(doc:Document)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const defaults=(root?:Element)=>child(child(child(root,"docDefaults"),"rPrDefault"),"rPr");
const current=(pr?:Element)=>val(pr,"lang");
export type RangeDraft={at:number;from:number;to:number;language:string;exclude:"keep"|"yes"|"no"};

function ensure(parent:Element,key:string,order:string[]) {
  const old=child(parent,key);
  if (old) return old;
  const next=Array.from(parent.children).find(e=>order.indexOf(e.localName)>order.indexOf(key));
  return parent.insertBefore(parent.ownerDocument.createElementNS(W,"w:"+key),next??null);
}
function setLanguage(pr:Element,value:string) {
  const tag=languageTag(value);
  const lang=ensure(pr,"lang",runOrder);
  set(lang,"val",tag);
  if (/^(ko|ja|zh)(-|$)/i.test(tag)) set(lang,"eastAsia",tag);
  if (/^(ar|he|fa|ur)(-|$)/i.test(tag)) set(lang,"bidi",tag);
}

function properties(styles?:Element) {
  const list=children(styles,"style");
  const byId=new Map(list.map(s=>[attr(s,"styleId"),s]));
  const base=list.find(s=>attr(s,"type")==="paragraph"&&["1","true"].includes(attr(s,"default")));
  function inherited(id:string,k:string) {
    const seen=new Set<string>();
    while (id&&!seen.has(id)) {
      seen.add(id);
      const style=byId.get(id),node=child(child(style,"rPr"),k);
      if (node) return node;
      id=val(style,"basedOn");
    }
  }
  return (p:Element,r:Element,k:string)=>{
    const pr=child(r,"rPr");
    const id=val(child(p,"pPr"),"pStyle")||(base?attr(base,"styleId"):"");
    return child(pr,k)??inherited(val(pr,"rStyle"),k)??inherited(id,k)??child(defaults(styles),k);
  };
}

function inspect(p:Element,get:ReturnType<typeof properties>,blocked:boolean) {
  const spans:(Span&{language:string;excluded:boolean})[]=[];
  const row:Paragraph={value:"",skip:[],marks:[],enabled:false};
  if (blocked||p.getElementsByTagNameNS(W,"rPrChange").length) return {row,spans};
  let marker=-1;
  for (const e of Array.from(p.children)) {
    if (e.namespaceURI!==W) return {row,spans};
    if (e.localName==="proofErr") {
      if (attr(e,"type")==="spellStart") marker=row.value.length;
      if (attr(e,"type")==="spellEnd"&&marker>=0) {
        if (row.value.length>marker) row.marks.push({start:marker,end:row.value.length});
        marker=-1;
      }
      continue;
    }
    if (["pPr","bookmarkStart","bookmarkEnd","commentRangeStart","commentRangeEnd"].includes(e.localName)) continue;
    if (e.localName!=="r"||Array.from(e.children).some(c=>c.namespaceURI!==W||!["rPr","t"].includes(c.localName))||
      children(e,"t").length!==1||on(get(p,e,"vanish"))||on(get(p,e,"webHidden"))) return {row,spans};
    const start=row.value.length;
    row.value+=text(e);
    const end=row.value.length;
    const excluded=on(get(p,e,"noProof"));
    spans.push({start,end,language:attr(get(p,e,"lang"),"val"),excluded});
    if (excluded) row.skip.push({start,end});
  }
  row.enabled=!!row.value.trim();
  return {row,spans};
}

function format(p:Element,range:Span,d:RangeDraft) {
  let offset=0;
  for (const r of children(p,"r")) {
    const word=text(r),left=offset;
    offset+=word.length;
    const a=Math.max(left,range.start),b=Math.min(offset,range.end);
    if (a>=b) continue;
    for (const [start,end] of [[left,a],[a,b],[b,offset]]) {
      if (end<=start) continue;
      const copy=r.cloneNode(true) as Element,t=child(copy,"t")!;
      t.textContent=word.slice(start-left,end-left);
      t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
      if (start===a) {
        const pr=ensure(copy,"rPr",["rPr","t"]);
        if (d.language.trim()) setLanguage(pr,d.language);
        if (d.exclude!=="keep") set(ensure(pr,"noProof",runOrder),"val",d.exclude==="yes"?"1":"0");
      }
      r.before(copy);
    }
    r.remove();
  }
}

type Selection={paraId:string|null;paragraphText:string;selectedText:string;before:string};
export function languageSource(bytes:Uint8Array,model:Properties,selection:Selection|null) {
  const {paras,blocked,copy,zip}=fieldDocument(bytes,model,()=>undefined);
  const links=zip.readEntryBytes(rels);
  const styles=links?Array.from(parse(links,"Relationships",relNS).documentElement.children)
    .filter(r=>r.getAttribute("Type")?.endsWith("/styles")):[];
  if (styles.length>1||styles[0]?.getAttribute("TargetMode")==="External") throw Error("스타일 연결을 확인하세요.");
  const path=styles.length?resolveRelTarget(rels,styles[0].getAttribute("Target")??""):"word/styles.xml";
  const raw=zip.readEntryBytes(path);
  if (!!raw!==!!styles.length) throw Error("문서 스타일 파일과 연결이 일치하지 않습니다.");
  const styleDoc=raw?parse(raw,"styles"):undefined;
  const get=properties(styleDoc?.documentElement);
  const inspected=paras.map((p,i)=>inspect(p,get,blocked.has(i)));
  const rows=inspected.map(i=>i.row);
  const labels=rows.map((r,i)=>(i+1)+"문단 · "+(r.enabled?r.value.slice(0,42):"보존 전용"));
  let at=-1,from=0,to=0;
  if (selection?.selectedText) {
    const matches=rows.map((r,i)=>r.enabled&&r.value===selection.paragraphText?i:-1).filter(i=>i>=0);
    const i=matches.length===1?matches[0]:matches.find(j=>selection.paraId&&
      paras[j].getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection.paraId);
    if (i!==undefined&&rows[i].value.startsWith(selection.before+selection.selectedText)) {
      const points=boundaries(rows[i].value);
      const a=points.indexOf(selection.before.length),b=points.indexOf(selection.before.length+selection.selectedText.length);
      if (a>=0&&b>a) {at=i;from=a;to=b;}
    }
  }
  const draft:RangeDraft={at,from,to,language:"",exclude:"keep"};
  function range(d:RangeDraft) {
    const item=inspected[d.at];
    if (!item?.row.enabled) throw Error("일반 본문 문단을 선택하세요.");
    const points=boundaries(item.row.value),start=points[d.from],end=points[d.to];
    if (start===undefined||end===undefined||start>=end) throw Error("선택할 글자 범위를 확인하세요.");
    const parts=item.spans.filter(s=>s.start<end&&start<s.end);
    const common=(values:string[])=>new Set(values).size>1?"혼합":values[0];
    return {start,end,value:item.row.value.slice(start,end),
      language:common(parts.map(s=>s.language||"미지정")),proof:common(parts.map(s=>s.excluded?"검사 제외":"검사 포함"))};
  }
  function save(defaultTag:string,d:RangeDraft) {
    const selected=!!d.language.trim()||d.exclude!=="keep";
    if (!selected&&!defaultTag.trim()) throw Error("변경할 언어나 검사 설정을 선택하세요.");
    return copy((body,files)=>{
      if (defaultTag.trim()) {
        const doc=styleDoc?styleDoc.cloneNode(true) as Document:addWordPart(files,"styles");
        const defs=ensure(doc.documentElement,"docDefaults",["docDefaults","latentStyles","style"]);
        const run=ensure(defs,"rPrDefault",["rPrDefault","pPrDefault"]);
        setLanguage(ensure(run,"rPr",[]),defaultTag);
        files[path]=encode(doc);
      }
      if (selected) format(children(body,"p")[d.at],range(d),d);
    });
  }
  function corrections(settings:Preferences) {
    const changes:{at:number;before:string;after:string}[]=[];
    rows.forEach((r,at)=>{
      const after=correct(r,settings);
      if (after!==r.value) changes.push({at,before:r.value,after});
    });
    return changes;
  }
  function apply(settings:Preferences) {
    const changes=corrections(settings);
    if (!changes.length) throw Error("고칠 내용이 없습니다.");
    return copy(body=>{
      const ps=children(body,"p");
      for (const {at,after} of changes) {
        let offset=0;
        for (const run of children(ps[at],"r")) {
          const t=child(run,"t")!,end=offset+(t.textContent?.length??0);
          t.textContent=after.slice(offset,end);
          offset=end;
        }
      }
    });
  }
  return {rows,labels,draft,range,save,apply,corrections,language:current(defaults(styleDoc?.documentElement))};
}
export type LanguageSource=ReturnType<typeof languageSource>;
