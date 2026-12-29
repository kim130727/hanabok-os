import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {sectionNodes,ensureSectionProperty} from "./docxPageXml";
import {encodeRule,sameRule,type LineRule} from "./docxLineNumbers";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const part="word/document.xml";
const children=(p:Element|undefined,k:string)=>Array.from(p?.children??[]).filter(e=>e.namespaceURI===W && e.localName===k);
const child=(p:Element|undefined,k:string)=>children(p,k)[0];
const attr=(e:Element|undefined,k:string)=>e?.getAttributeNS(W,k)??"";
const val=(p:Element|undefined,k:string)=>attr(child(p,k),"val");
const enabled=(e:Element)=>!["0","off","false"].includes(attr(e,"val"));
const suppression="suppressLineNumbers";

function hiddenStyles(root?:Element) {
  const base=child(child(child(root,"docDefaults"),"pPrDefault"),"pPr");
  const styles=new Map<string,Element>();
  let normal="";
  for (const s of children(root,"style")) {
    if ((attr(s,"type")||"paragraph")!=="paragraph") continue;
    const id=attr(s,"styleId");
    styles.set(id,s);
    if (["1","true","on"].includes(attr(s,"default"))) normal=id;
  }
  const cache=new Map<string,boolean>();
  return (name:string)=>{
    const id=styles.has(name)?name:normal;
    if (cache.has(id)) return cache.get(id)!;
    const seen=new Set<string>();
    let key=id,flag=child(base,suppression);
    while (key && styles.has(key)) {
      if (seen.has(key)) throw Error("문단 스타일 상속 관계를 확인하세요.");
      seen.add(key);
      const style=styles.get(key);
      const local=child(child(style,"pPr"),suppression);
      if (local) {flag=local;break;}
      key=val(style,"basedOn");
    }
    const hidden=!!flag && enabled(flag);
    cache.set(id,hidden);
    return hidden;
  };
}

function readRule(section?:Element):LineRule|null {
  const node=child(section,"lnNumType");
  if (!node) return null;
  const distance=attr(node,"distance");
  return {start:String(Number(attr(node,"start")||0)+1),every:attr(node,"countBy")||"1",
    restart:attr(node,"restart")||"newPage",distance:distance?String(Number(distance)/20):""};
}

function writeSuppression(p:Element,hidden:boolean,inherited:boolean) {
  const doc=p.ownerDocument;
  const props=child(p,"pPr")??p.insertBefore(doc.createElementNS(W,"w:pPr"),p.firstChild);
  const old=child(props,suppression);
  if (inherited===hidden) { old?.remove(); return; }
  const earlier="pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr".split(" ");
  const after=Array.from(props.children).find(c=>!earlier.includes(c.localName));
  const flag=old??props.insertBefore(doc.createElementNS(W,"w:"+suppression),after??null);
  flag.setAttributeNS(W,"w:val",hidden?"1":"0");
}

export function lineSource(bytes:Uint8Array) {
  const zip=readZipEntries(bytes);
  const doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body");
  const settings=zip.readEntryBytes("word/settings.xml");
  if (!body || settings && parse(settings,"settings").getElementsByTagNameNS(W,"documentProtection").length ||
      ["permStart","sectPrChange","pPrChange"].some(k=>doc.getElementsByTagNameNS(W,k).length))
    throw Error("보호 문서 또는 문단·구역 변경 이력이 있는 문서에서는 줄 번호를 바꿀 수 없습니다.");
  const styleData=zip.readEntryBytes("word/styles.xml");
  const inherited=hiddenStyles(styleData?parse(styleData,"styles").documentElement:undefined);
  const rules=sectionNodes(body).map(readRule);
  const hidden=new Set<number>();
  let section=0;
  const paragraphs=children(body,"p").map((p,index)=>{
    const props=child(p,"pPr");
    const base=inherited(val(props,"pStyle"));
    const flag=child(props,suppression);
    if (flag?enabled(flag):base) hidden.add(index);
    const text=Array.from(p.getElementsByTagNameNS(W,"t"),e=>e.textContent).join("");
    const row={section,text,inherited:base};
    if (child(props,"sectPr")) section++;
    return row;
  });
  const tables=children(body,"tbl").length;
  return {rules,paragraphs,hidden,tables,
    createCopy(next:(LineRule|null)[],suppressed:Set<number>) {
      if (next.length!==rules.length) throw Error("구역 수가 변경되었습니다.");
      const copy=doc.cloneNode(true) as XMLDocument;
      const b=child(copy.documentElement,"body")!;
      const sections=sectionNodes(b);
      next.forEach((rule,i)=>{
        if (sameRule(rule,rules[i])) return;
        if (!rule) { child(sections[i],"lnNumType")?.remove();return; }
        const target=sections[i]??b.appendChild(copy.createElementNS(W,"w:sectPr"));
        const node=ensureSectionProperty(target,"lnNumType");
        for (const [key,v] of Object.entries(encodeRule(rule))) {
          if (v==="") node.removeAttributeNS(W,key);
          else node.setAttributeNS(W,"w:"+key,v);
        }
      });
      children(b,"p").forEach((p,i)=>{
        if (hidden.has(i)!==suppressed.has(i)) writeSuppression(p,suppressed.has(i),paragraphs[i].inherited);
      });
      const files:Record<string,Uint8Array>=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=key===part?
        new TextEncoder().encode(new XMLSerializer().serializeToString(copy)):zip.readEntryBytes(key)!;
      return zipSync(files,{level:6});
    }};
}
export type LineSource=ReturnType<typeof lineSource>;
