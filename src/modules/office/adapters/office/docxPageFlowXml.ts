import type {DocxEditorRef} from "@betteroffice/docx-react";
import {child,W,attr,set} from "./docxTableXml";
import {flowText,inlineMinimum,type PageMap} from "./docxPageFlow";

const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const all=(root:Element,name:string)=>Array.from(root.getElementsByTagNameNS(W,name));

function textHints(p:Element) {
  // Field instructions, revisions, equations and nested stories must not
  // receive layout characters. Do not join text across a tab or a real break.
  if (p.children.length===0) return;
  let texts:Element[]=[];
  function flush() {
    if (!texts.length) return;
    const input=texts.map(t=>t.textContent??"").join("");
    const result=flowText(input);
    if (result!==input) {
      let at=0;
      for (const t of texts) {
        const value=t.textContent??"";
        const start=at;
        for (const c of value) {
          if (result[at]==="\u2060"&&c!=="\u2060") at++;
          at+=c.length;
        }
        t.textContent=result.slice(start,at);
      }
    }
    texts=[];
  }
  for (const r of Array.from(p.children)) {
    if (r.namespaceURI!==W||r.localName!=="r") {
      flush();
      if (p.localName==="p"&&r.namespaceURI===W&&r.localName==="hyperlink") textHints(r);
      continue;
    }
    for (const e of Array.from(r.children)) {
      if (e.namespaceURI===W&&e.localName==="t") texts.push(e);
      else if (e.localName!=="rPr") flush();
    }
  }
  flush();
}

function fitImage(p:Element) {
  const spacing=child(child(p,"pPr"),"spacing");
  if (!spacing||attr(spacing,"lineRule")!=="atLeast") return;
  let minimum=0;
  for (const drawing of Array.from(p.getElementsByTagNameNS(wp,"inline"))) {
    const extent=drawing.getElementsByTagNameNS(wp,"extent")[0];
    minimum=Math.max(minimum,inlineMinimum(Number(extent?.getAttribute("cy")),
      Number(drawing.getAttribute("distT")),Number(drawing.getAttribute("distB"))));
  }
  if (minimum>Number(attr(spacing,"line"))) set(spacing,"line",minimum);
}

// Reduce only the unformatted terminal paragraph mark after a table. An
// explicit page/section break, styled paragraph or extra blank stays intact.
function compactTail(body:Element) {
  const last=body.lastElementChild;
  const p=last===child(body,"sectPr")?last?.previousElementSibling:last;
  const before=p?.previousElementSibling;
  if (!p||p.namespaceURI!==W||p.localName!=="p"||p.children.length||
      before?.namespaceURI!==W||before.localName!=="tbl") return;
  const make=(k:string)=>body.ownerDocument.createElementNS(W,"w:"+k);
  const pr=make("pPr"),spacing=make("spacing");
  set(spacing,"before",0);set(spacing,"after",0);
  set(spacing,"lineRule","exact");set(spacing,"line",20);
  pr.append(spacing);p.append(pr);
}

export function preparePageFlow(root:Element) {
  const body=child(root,"body");
  if (!body) return;
  let fieldDepth=0;
  for (const p of all(body,"p")) {
    const fields=all(p,"fldChar");
    if (!fieldDepth&&!fields.length&&!all(p,"instrText").length) textHints(p);
    for (const f of fields) {
      const kind=attr(f,"fldCharType");
      if (kind==="begin") fieldDepth++;
      if (kind==="end"&&fieldDepth) fieldDepth--;
    }
    fitImage(p);
  }
  compactTail(body);
}

// Virtualized editors need not mount all pages. Prefer a complete Rust map;
// a refused or truncated export falls back to the existing mirror checks.
export async function pageMap(api:DocxEditorRef):Promise<PageMap|undefined> {
  try {
    const result=await api.exportStructuredWithPages({revisionView:"markup",stories:["body"]});
    if (!result.ok) return;
    const {layout,structured}=result.content;
    const story=structured.stories.find(s=>s.kind==="body");
    if (!story||layout.truncated||structured.truncated) return;
    const paragraphs=story.blocks.filter(b=>b.kind==="paragraph"||b.kind==="heading").map(b=>b.id);
    return {pages:layout.pages,paragraphs,fragments:layout.fragments};
  } catch {return;}
}
