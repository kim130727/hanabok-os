import type {Properties} from "./documentProperties";
import {add,fieldDocument,paragraphPages,run,wrap} from "./docxFieldXml";
import {parse} from "./docxSettingsXml";
import {resolveRelTarget,type readZipEntries} from "./ooxmlPackage.js";
import {W,attr,child,children,set,text,val} from "./docxTableXml";
import {citation,empty,indexCode,indexOptions,indexRows,markCode,readMark,type Draft,type Item,type Row} from "./docxIndex";

const tag="Hanabok.Index.1";
const all=(p:Element,k:string)=>Array.from(p.getElementsByTagNameNS(W,k));
const blocks=(body:Element)=>children(body,"sdt").filter(s=>val(child(s,"sdtPr"),"tag")===tag);

function sources(zip:ReturnType<typeof readZipEntries>) {
  const path="word/_rels/document.xml.rels",bytes=zip.readEntryBytes(path);
  const rel="http://schemas.openxmlformats.org/package/2006/relationships";
  const b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography";
  const found=new Map<string,string>();
  if (bytes) for (const e of parse(bytes,"Relationships",rel).getElementsByTagNameNS(rel,"Relationship")) {
    if (e.getAttribute("Type")!=="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"||
      e.getAttribute("TargetMode")==="External") continue;
    const part=zip.readEntryBytes(resolveRelTarget(path,e.getAttribute("Target")??""));
    if (!part) continue;
    let root:Element;
    try {root=parse(part,"Sources",b).documentElement;} catch {continue;}
    for (const source of root.getElementsByTagNameNS(b,"Source")) {
      const value=(key:string)=>source.getElementsByTagNameNS(b,key)[0]?.textContent?.trim()??"";
      const id=value("Tag");
      try {citation(id);} catch {continue;}
      const label=[value("Last")||value("Corporate")||value("Title")||id,value("Year")].filter(Boolean).join(", ");
      found.set(id,found.has(id)?"":label);
    }
  }
  return new Map([...found].filter(([,v])=>v));
}

function ranges(body:Element,paras:Element[],pages:string[]) {
  const ends=new Map<string,Element|null>(),found=new Map<string,string>();
  for (const e of all(body,"bookmarkEnd")) {
    const id=attr(e,"id");
    ends.set(id,ends.has(id)?null:e);
  }
  const ord=new Map(paras.map((p,i)=>[p,i]));
  const used=new Set<string>(),starts=all(body,"bookmarkStart");
  const ids=new Set<string>();
  for (const start of starts) {
    const id=attr(start,"id");
    if (ids.has(id)) ends.delete(id);
    ids.add(id);
  }
  for (const start of starts) {
    const name=attr(start,"name"),id=attr(start,"id"),end=ends.get(id);
    if (used.has(name)) {found.delete(name);continue;}
    used.add(name);
    if (!/^\d+$/.test(id)||!end||!/^[_\p{L}][_\p{L}\p{N}]*$/u.test(name)||
      !(start.compareDocumentPosition(end)&Node.DOCUMENT_POSITION_FOLLOWING)) continue;
    const a=ord.get(start.parentElement!),z=ord.get(end.parentElement!);
    if (a===undefined||z===undefined) continue;
    found.set(name,a===z||pages[a]===pages[z]&&pages[a]!=="?"?pages[a]:pages[a]+"–"+pages[z]);
  }
  return found;
}

function collect(body:Element,paras:Element[],pages:string[],bookmarks:Map<string,string>) {
  const items:Item[]=[];
  function include(code:string,at:number) {
    if (!/^\s*XE\b/i.test(code)) return;
    if (at<0) throw Error("일반 본문 밖에 XE 필드가 있어 색인을 계산할 수 없습니다.");
    const mark=readMark(code);
    const page=mark.bookmark?bookmarks.get(mark.bookmark):pages[at];
    if (!page) throw Error("색인 책갈피의 범위를 확인하세요. "+mark.bookmark);
    items.push({...mark,page});
  }
  const ord=new Map(paras.map((p,i)=>[p,i]));
  let code="",at=-1;
  function flush() {include(code,at);code="";}
  for (const e of all(body,"*")) {
    if (e.localName==="fldChar") flush();
    if (e.localName==="instrText"||e.localName==="fldSimple") {
      const p=e.localName==="instrText"?e.parentElement?.parentElement:e.parentElement;
      const index=p?ord.get(p)??-1:-1;
      if (e.localName==="fldSimple") include(attr(e,"instr"),index);
      else {if (index!==at) flush();at=index;code+=e.textContent;}
    }
  }
  flush();
  return items;
}

function previous(s:Element) {
  const props=child(s,"sdtPr"),content=child(s,"sdtContent");
  if (!content||child(props,"lock")||child(props,"dataBinding")||
    all(content,"fldChar").some(e=>["1","true","on"].includes(attr(e,"fldLock")))||
    all(content,"fldChar").map(e=>attr(e,"fldCharType")).join()!=="begin,separate,end"||
    Array.from(content.getElementsByTagNameNS("*","*")).some(e=>e.namespaceURI!==W||
      !["p","pPr","pStyle","ind","r","rPr","b","sz","t","fldChar","instrText"].includes(e.localName)))
    throw Error("잠금 또는 추가 개체가 있는 색인은 갱신할 수 없습니다.");
  // Never discard text a user added outside the generated field result.
  let inside=false;
  for (const node of all(content,"*")) {
    if (node.localName==="fldChar") inside=attr(node,"fldCharType")==="separate";
    if (!inside&&node.localName==="t") throw Error("색인 필드 밖의 텍스트를 확인하세요.");
  }
  return indexOptions(all(content,"instrText").map(e=>e.textContent).join(""));
}
function writeIndex(root:Element,code:string,rows:Row[]) {
  const original=blocks(root)[0];
  const s=original??root.insertBefore(root.ownerDocument.createElementNS(W,"w:sdt"),child(root,"sectPr")??null);
  if (!original) {
    const props=add(s,"sdtPr");
    add(props,"alias","색인");
    add(props,"tag",tag);
  }
  const content=child(s,"sdtContent")??add(s,"sdtContent");
  content.replaceChildren();
  const ps=rows.map(row=>{
    const p=add(content,"p"),pr=add(p,"pPr");
    add(pr,"pStyle","Index"+(row.level||"Heading"));
    if (row.level===2) set(add(pr,"ind"),"left",360);
    run(p,row.label+(row.refs?"    "+row.refs:""),row.level?11:14,!row.level);
    return p;
  });
  wrap(ps,code,true);
}

export function indexSource(bytes:Uint8Array,model:Properties,canvas:HTMLElement,paraId:string|null) {
  const {body,paras,copy,blocked,zip}=fieldDocument(bytes,model,()=>undefined);
  const pageFor=paragraphPages(canvas),labels=paras.map(p=>text(p).trim());
  const pages=labels.map((s,i)=>s?pageFor(i,s):"?");
  const bookmarks=ranges(body,paras,pages),refs=sources(zip),existing=blocks(body);
  let items:Item[]=[],issue="",options:Pick<Draft,"locale"|"heads">={locale:"ko-KR",heads:true};
  try {
    items=collect(body,paras,pages,bookmarks);
    if (existing.length>1) throw Error("관리 대상 색인이 여러 개여서 갱신할 수 없습니다.");
    if (existing.length) options=previous(existing[0]);
  } catch(err) {issue=(err as Error).message;}
  const selected=paras.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  const draft:Draft={...empty,...options,mode:existing.length?"index":"mark",at:Math.max(0,selected),
    source:[...refs.keys()][0]??"",include:true};
  function preview(d:Draft) {
    if (d.mode!=="index"&&(!paras[d.at]||blocked.has(d.at))) throw Error("변경 기록이나 복합 필드 밖의 본문 문단을 선택하세요.");
    if (d.mode==="cite") {
      const label=refs.get(d.source);
      if (!label) throw Error("연결할 수 있는 인용 원본이 없습니다.");
      return {code:citation(d.source),value:" ("+label+")",index:"",rows:[]};
    }
    const code=d.mode==="mark"?markCode(d):"";
    const page=d.bookmark?bookmarks.get(d.bookmark):pages[d.at];
    if (code&&!page) throw Error("올바른 책갈피를 선택하세요.");
    if (code&&!d.include) return {code,value:"",index:"",rows:[]};
    if (issue) throw Error(issue);
    const next=code?[...items,{...readMark(code),page:page!}]:items;
    return {code,value:"",index:indexCode(d.locale,d.heads),rows:indexRows(next,d.locale,d.heads)};
  }
  function save(d:Draft) {
    const {code,value,index,rows}=preview(d);
    return copy(root=>{
      const p=children(root,"p")[d.at];
      if (value) {
        const field=add(p,"fldSimple");
        set(field,"instr"," "+code+" ");
        set(field,"dirty","true");
        run(field,value,11,false);
      } else if (code) {
        const hidden=()=>{const r=add(p,"r");add(add(r,"rPr"),"vanish");return r;};
        set(add(hidden(),"fldChar"),"fldCharType","begin");
        const instr=add(hidden(),"instrText");
        instr.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
        instr.textContent=" "+code+" ";
        set(add(hidden(),"fldChar"),"fldCharType","end");
      }
      if (index) writeIndex(root,index,rows);
    });
  }
  return {draft,preview,save,refs,bookmarks,existing:!!existing.length,count:items.length,
    paragraphs:labels.map((s,i)=>(i+1)+". "+(s.slice(0,38)||"본문 문단"))};
}
export type IndexSource=ReturnType<typeof indexSource>;
