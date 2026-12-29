import { zipSync } from "fflate";
import { readZipEntries } from "./ooxmlPackage.js";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const part = "word/document.xml";
const children = (e: Element, name: string) =>
  Array.from(e.children).filter(c => c.namespaceURI === W && c.localName === name);
const child = (e: Element | undefined, name: string) => e && children(e,name)[0];
const val = (e?: Element) => e?.getAttributeNS(W,"val") ?? "";
const enabled = (e?: Element) => !!e && !["0","off","false"].includes(val(e));
const parse = (data: Uint8Array) => {
  const source = new TextDecoder("utf-8",{fatal:true}).decode(data);
  if (/<!DOCTYPE/i.test(source)) throw Error("지원하지 않는 문서 구조입니다.");
  const xml = new DOMParser().parseFromString(source,"application/xml");
  if (xml.querySelector("parsererror")) throw Error("문서 구조를 읽지 못했습니다.");
  return xml;
};

export function directionDocument(bytes: Uint8Array,allowTabs=false) {
  const zip = readZipEntries(bytes);
  const settings = zip.readEntryBytes("word/settings.xml");
  if (settings && parse(settings).getElementsByTagNameNS(W,"documentProtection").length)
    throw Error("보호된 문서에서는 조판을 변경할 수 없습니다.");
  const xml = parse(zip.readEntryBytes(part)!);
  const body = child(xml.documentElement,"body");
  if (!body || xml.documentElement.lookupNamespaceURI("w") !== W ||
      xml.getElementsByTagNameNS(W,"permStart").length)
    throw Error("단순 본문 문단만 지원합니다.");
  const paragraphs = children(body,"p").flatMap((p,index) => {
    const props = child(p,"pPr");
    const runs = children(p,"r");
    if (!runs.length || Array.from(p.children).some(c=>c !== props && !runs.includes(c)) ||
        child(props,"pPrChange") || runs.some(r => {
          const rp = child(r,"rPr");
          return child(rp,"vanish") || child(rp,"rPrChange") ||
            Array.from(r.children).some(c=>c !== rp && (c.namespaceURI !== W || (c.localName !== "t" && !(allowTabs && c.localName==="tab"))));
        })) return [];
    const text = runs.map(r=>Array.from(r.children).map(t=>t.localName==="tab"?"\t":t.localName==="t"?t.textContent:"").join(""));
    if (!text.join("").trim()) return [];
    const flow = val(child(props,"textDirection")) || "lrTb";
    if (!["lrTb","tbRl","tbRlV"].includes(flow)) return [];
    const rtl = enabled(child(props,"bidi"));
    const directions = runs.map(r=>{
      const flag = child(child(r,"rPr"),"rtl");
      return flag ? enabled(flag) ? "rtl" : "ltr" : "auto";
    });
    return [{p,index,runs,text,list:!!child(props,"numPr"),flow,rtl,directions}];
  });
  if (!paragraphs.length) throw Error("조판을 변경할 수 있는 단순 본문 문단이 없습니다.");
  return {zip,xml,paragraphs};
}

export type DirectionDocument = ReturnType<typeof directionDocument>;
export type DirectionChoice = Pick<DirectionDocument["paragraphs"][number],"flow"|"rtl"|"directions">;

// Insert at the schema position without moving numbering, styles or section breaks.
function setProperty(parent: Element, name: string, value: string | null, following: string) {
  const doc = parent.ownerDocument;
  const container = parent.localName+"Pr";
  let props = child(parent,container);
  if (!props) {
    if (value === null) return;
    props = doc.createElementNS(W,"w:"+container);
    parent.insertBefore(props,parent.firstChild);
  }
  const old = child(props,name);
  if (value === null) { old?.remove(); return; }
  const element = old ?? doc.createElementNS(W,"w:"+name);
  element.setAttributeNS(W,"w:val",value);
  if (!old) {
    const after = following.split(" ");
    props.insertBefore(element,Array.from(props.children).find(e=>after.includes(e.localName)) ?? null);
  }
}

export function directionCopy(source: DirectionDocument, changes: Map<number,DirectionChoice>) {
  const {zip,xml,paragraphs} = source;
  const copy = xml.cloneNode(true) as XMLDocument;
  const nodes = children(child(copy.documentElement,"body")!,"p");
  for (const [id,next] of changes) {
    const before = paragraphs[id];
    const p = nodes[before.index];
    if (next.rtl !== before.rtl)
      setProperty(p,"bidi",next.rtl?"1":"0","adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange");
    if (next.flow !== before.flow)
      setProperty(p,"textDirection",next.flow,"textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange");
    children(p,"r").forEach((run,i)=>{
      const dir = next.directions[i];
      if (dir !== before.directions[i])
        setProperty(run,"rtl",dir==="auto"?null:dir==="rtl"?"1":"0","cs em lang eastAsianLayout specVanish oMath rPrChange");
    });
  }
  const files: Record<string,Uint8Array> = Object.create(null);
  for (const name of zip.entries.keys())
    files[name] = name === part ? new TextEncoder().encode(new XMLSerializer().serializeToString(copy)) : zip.readEntryBytes(name)!;
  return zipSync(files,{level:6});
}
