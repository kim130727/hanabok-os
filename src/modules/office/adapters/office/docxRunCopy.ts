import {underlineSlices,type UnderlineRange} from "./docxUnderline";
import {zipSync} from "fflate";
import {directionDocument} from "./docxDirection";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const textTag = (run:Element) => run.getElementsByTagNameNS(W,"t")[0];

// Match the editor snapshot once. Never guess between identical paragraphs.
export function selectedRuns(bytes:Uint8Array, range:UnderlineRange) {
  const {paragraphs,xml,zip} = directionDocument(bytes);
  const matches = paragraphs.filter(p=>p.text.join("")===range.text);
  const para = matches.length===1 ? matches[0] : matches.find(p=>
    p.p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===range.paraId);
  if (!para || range.story!=="body") throw Error("고유한 본문 문단의 글자를 선택하세요.");
  let {start,end}=range;
  if (start===end) {
    // At a boundary use the run on the right, except at paragraph end.
    const cursor=Math.min(start,range.text.length-1);
    const hit=underlineSlices(para.text,cursor,cursor+1)[0];
    start=cursor-hit.start;
    end=start+hit.text.length;
  }
  const spans=underlineSlices(para.text,start,end).map(slice=>{
    const run=para.runs[slice.index];
    if (run.getElementsByTagNameNS(W,"t").length!==1) throw Error("단순 글자 구간만 지원합니다.");
    return {...slice,run};
  });
  return {spans,zip,createCopy(apply:(props:Element,text:Element)=>void) {
    for (const {run,start,end,text} of spans) {
      for (const [from,to] of [[0,start],[start,end],[end,text.length]]) {
        if (from===to) continue;
        const copy=run.cloneNode(true) as Element;
        const t=textTag(copy);
        t.textContent=text.slice(from,to);
        t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
        if (from===start) {
          let props=copy.getElementsByTagNameNS(W,"rPr")[0];
          if (!props) {
            props=xml.createElementNS(W,"w:rPr");
            copy.insertBefore(props,t);
          }
          apply(props,t);
        }
        run.parentNode!.insertBefore(copy,run);
      }
      run.remove();
    }
    const files:Record<string,Uint8Array>=Object.create(null);
    for(const key of zip.entries.keys()) files[key]=key==="word/document.xml"?
      new TextEncoder().encode(new XMLSerializer().serializeToString(xml)):zip.readEntryBytes(key)!;
    return zipSync(files,{level:6});
  }};
}
