import {preparePageFlow} from "./docxPageFlowXml";
import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {W,part,attr,child,children,on,text,val} from "./docxTableXml";
import {commentSource} from "./docxCommentsXml";
import {paragraphRange,type PrintOptions} from "./docxPrint";

const all=(e:Element,k:string)=>Array.from(e.getElementsByTagNameNS(W,k));
const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const encode=(doc:Document)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const story=/^word\/(document|header[^/]*|footer[^/]*|footnotes|endnotes|comments)\.xml$/;
const readStory=(data:Uint8Array,path:string)=>parse(data,path.includes("/header")?"hdr":
  path.includes("/footer")?"ftr":path.slice(5,-4));

// Resolve direct run formatting before character and paragraph styles.
// Only the temporary print package is changed, never the editor buffer.
function visibility(styles?:Element) {
  const map=new Map(children(styles,"style").map(s=>[attr(s,"styleId"),s]));
  const base=children(styles,"style").find(s=>attr(s,"type")==="paragraph"&&["1","true"].includes(attr(s,"default")));
  const defaults=child(child(child(styles,"docDefaults"),"rPrDefault"),"rPr");
  function inherited(id:string,key:string) {
    const seen=new Set<string>();
    while (id&&!seen.has(id)) {
      seen.add(id);
      const s=map.get(id),setting=child(child(s,"rPr"),key);
      if (setting) return setting;
      id=val(s,"basedOn");
    }
  }
  return (r:Element)=>{
    const pr=child(r,"rPr");
    let p=r.parentElement;
    while (p&&!(p.namespaceURI===W&&p.localName==="p")) p=p.parentElement;
    const style=val(child(p??undefined,"pPr"),"pStyle")||(base?attr(base,"styleId"):"");
    return ["vanish","webHidden"].some(k=>on(child(pr,k)??inherited(val(pr,"rStyle"),k)??inherited(style,k)??child(defaults,k)));
  };
}

function prepareStory(root:Element,hidden:(r:Element)=>boolean,o:PrintOptions) {
  for (const r of all(root,"r")) {
    if (hidden(r)&&!o.hidden) r.remove();
    else for (const key of ["vanish","webHidden"]) child(child(r,"rPr"),key)?.remove();
  }
  if (!o.background) {
    child(root,"background")?.remove();
    for (const a of Array.from(root.getElementsByTagNameNS(wp,"anchor")))
      if (["1","true","on"].includes(a.getAttribute("behindDoc")??"")) a.remove();
    for (const pict of all(root,"pict")) {
      for (const shape of Array.from(pict.getElementsByTagNameNS("urn:schemas-microsoft-com:vml","shape")))
        if (/z-index\s*:\s*-\d/i.test(shape.getAttribute("style")??"")) shape.remove();
    }
  }
}

export function printSource(bytes:Uint8Array,total:number,current:number,selection:{paraId:string|null;paragraphText:string}|null,original?:Uint8Array) {
  const zip=readZipEntries(bytes);
  const raw=zip.readEntryBytes(part)!;
  const rawStyles=zip.readEntryBytes("word/styles.xml");
  const styles=rawStyles?parse(rawStyles,"styles"):undefined;
  const hidden=visibility(styles?.documentElement);
  const doc=parse(raw,"document"),body=child(doc.documentElement,"body");
  if (!body) throw Error("문서 본문이 없습니다.");
  if (original) {
    // An engine snapshot can lose hidden formatting. Never print those runs as visible text.
    const prior=readZipEntries(original);
    const oldStyles=prior.readEntryBytes("word/styles.xml");
    const wasHidden=visibility(oldStyles?parse(oldStyles,"styles").documentElement:undefined);
    for (const path of prior.entries.keys()) {
      if (!story.test(path)) continue;
      const old=readStory(prior.readEntryBytes(path)!,path);
      const before=all(old.documentElement,"r").filter(wasHidden).map(text);
      if (!before.length) continue;
      const next=zip.readEntryBytes(path);
      const after=next?all(readStory(next,path).documentElement,"r").filter(hidden).map(text):[];
      if (before.length!==after.length||before.some((s,i)=>s!==after[i]))
        throw Error("편집 후 숨김 텍스트의 서식을 확인할 수 없어 출력을 중단했습니다.");
    }
  }
  const paragraphs=children(body,"p");
  const labels=paragraphs.map((p,i)=>{
    const visible=all(p,"r").filter(r=>!hidden(r)).map(text).join("").trim();
    return (i+1)+"문단 · "+(visible.slice(0,42)||"본문");
  });
  let initial=selection?.paraId?paragraphs.findIndex(p=>
    p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection.paraId):-1;
  if (initial<0&&selection?.paragraphText) {
    const hits=paragraphs.map((p,i)=>text(p)===selection.paragraphText?i:-1).filter(i=>i>=0);
    if (hits.length===1) initial=hits[0];
  }
  function prepare(o:PrintOptions) {
    const files:Record<string,Uint8Array>=Object.create(null);
    const anchors=new Map<number,string[]>();
    for (const path of zip.entries.keys()) {
      const data=zip.readEntryBytes(path)!;
      if (!story.test(path)) {files[path]=data;continue;}
      const copy=readStory(data,path);
      const root=copy.documentElement;
      if (path===part&&o.scope==="selection") {
        const target=child(root,"body")!;
        const [first,last]=paragraphRange(o,paragraphs.length);
        const keep=new Set(children(target,"p").slice(first,last+1));
        for (const el of Array.from(target.children))
          if (!keep.has(el)&&el!==child(target,"sectPr")) el.remove();
        for (const section of all(root,"sectPr")) {
          for (const key of ["headerReference","footerReference"])
            for (const ref of children(section,key)) ref.remove();
        }
      }
      prepareStory(root,hidden,o);
      if (path===part) preparePageFlow(root);
      if (path===part&&o.comments) {
        children(child(root,"body"),"p").forEach((p,i)=>{
          const ids=all(p,"commentReference").map(ref=>attr(ref,"id"));
          if (ids.length) anchors.set(i,ids);
        });
      }
      files[path]=encode(copy);
    }
    if (styles) {
      const copy=styles.cloneNode(true) as Document;
      for (const k of ["vanish","webHidden"]) for (const e of all(copy.documentElement,k)) e.remove();
      files["word/styles.xml"]=encode(copy);
    }
    const buffer=zipSync(files,{level:1});
    const comments=o.comments?commentSource(buffer,false,null).list:[];
    return {buffer,anchors,comments};
  }
  return {labels,initial,total,current,prepare};
}
export type PrintSource=ReturnType<typeof printSource>;
