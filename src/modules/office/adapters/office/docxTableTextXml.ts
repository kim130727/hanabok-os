import {W,child,children,set} from "./docxTableXml";
import {chars,dimensions,type Separator} from "./docxStructure";
import type {SizeTable} from "./docxCellSize";

export function add(parent:Element,key:string) {
  return parent.appendChild(parent.ownerDocument.createElementNS(W,"w:"+key));
}
export function cloneWithoutIds(e:Element,deep=true) {
  const copy=e.cloneNode(deep) as Element;
  for (const item of [copy,...Array.from(copy.getElementsByTagNameNS(W,"p"))]) {
    for (const a of Array.from(item.attributes))
      if (["paraId","textId","tblId","rowId"].includes(a.localName)) item.removeAttributeNode(a);
  }
  return copy;
}
export function plain(p:Element) {
  return Array.from(p.getElementsByTagNameNS(W,"*")).map(e=>e.localName==="t"?e.textContent:
    e.localName==="tab"&&e.parentElement?.localName==="r"?"\t":e.localName==="br"?"\n":"").join("");
}
function simple(p:Element) {
  if (p.namespaceURI!==W||p.localName!=="p"||
    Array.from(p.children).some(e=>e.namespaceURI!==W||!["pPr","r"].includes(e.localName))||
    children(p,"r").some(r=>Array.from(r.children).some(e=>e.namespaceURI!==W||!["rPr","t","tab"].includes(e.localName)))||
    ["sectPr","numPr","pPrChange","rPrChange","ins","del"].some(k=>p.getElementsByTagNameNS(W,k).length))
    throw Error("구역 나누기, 목록, 개체, 책갈피 등이 없는 일반 문단만 변환할 수 있습니다.");
}
export function paragraphs(body:Element,start:number,end:number,sep:Separator) {
  if (!Number.isInteger(start)||!Number.isInteger(end)||start<0||end<start||end>=body.children.length)
    throw Error("변환할 본문 문단을 순서대로 선택하세요.");
  const source=Array.from(body.children).slice(start,end+1);
  source.forEach(simple);
  const lines=source.map(plain);
  return {...dimensions(lines,sep),source,lines};
}
function token(r:Element,value:string) {
  if (value==="\t") add(r,"tab");
  else {
    const t=add(r,"t");
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
    t.textContent=value;
  }
}
export function fromText(body:Element,start:number,end:number,sep:Separator) {
  const {source,cols}=paragraphs(body,start,end,sep);
  const table=body.ownerDocument.createElementNS(W,"w:tbl");
  const pr=add(table,"tblPr"),width=add(pr,"tblW");
  set(width,"type","pct");set(width,"w",5000);
  const borders=add(pr,"tblBorders");
  for (const k of ["top","left","bottom","right","insideH","insideV"]) {
    const line=add(borders,k);
    set(line,"val","single");set(line,"sz",4);set(line,"color","auto");
  }
  const grid=add(table,"tblGrid");
  for (let i=0;i<cols;i++) set(add(grid,"gridCol"),"w",Math.floor(9000/cols));
  for (const p of source) {
    const tr=add(table,"tr");
    function next() {
      const tc=add(tr,"tc");
      const target=tc.appendChild(cloneWithoutIds(p,false));
      const pp=child(p,"pPr");
      if (pp) target.appendChild(pp.cloneNode(true));
      return target;
    }
    let target=next();
    for (const r of children(p,"r")) {
      for (const el of Array.from(r.children)) {
        if (el.localName==="rPr") continue;
        const value=el.localName==="tab"?"\t":el.textContent??"";
        value.split(chars[sep]).forEach((v,i)=>{
          if (i) target=next();
          if (!v) return;
          const run=target.appendChild(cloneWithoutIds(r,false));
          const rp=child(r,"rPr");
          if (rp) run.appendChild(rp.cloneNode(true));
          token(run,v);
        });
      }
    }
  }
  // Keep adjacent tables distinct when the converted block touches one.
  const before=source[0],after=source[source.length-1].nextElementSibling;
  if (before.previousElementSibling?.localName==="tbl") before.before(body.ownerDocument.createElementNS(W,"w:p"));
  before.before(table);
  if (after?.localName==="tbl") table.after(body.ownerDocument.createElementNS(W,"w:p"));
  for (const p of source) p.remove();
}
export function checkText(tbl:Element,sep:Separator) {
  for (const tr of children(tbl,"tr")) for (const tc of children(tr,"tc")) {
    const ps=children(tc,"p");
    if (ps.length!==1||Array.from(tc.children).some(e=>e.namespaceURI!==W||!["tcPr","p"].includes(e.localName)))
      throw Error("셀마다 일반 문단이 하나인 표만 텍스트로 바꿀 수 있습니다.");
    simple(ps[0]);
    if (plain(ps[0]).includes(chars[sep])) throw Error("셀 내용에 같은 구분자가 있습니다. 다른 구분자를 선택하세요.");
  }
}
export function toText(tbl:Element,t:SizeTable,sep:Separator) {
  checkText(tbl,sep);
  children(tbl,"tr").forEach((tr,i)=>{
    const cells=children(tr,"tc");
    const p=cloneWithoutIds(child(cells[0],"p"),false);
    const pp=child(child(cells[0],"p"),"pPr");
    if (pp) {
      const props=p.appendChild(pp.cloneNode(true) as Element);
      child(props,"cnfStyle")?.remove();
    }
    let j=0;
    for (let col=0;col<t.grid.length;col++) {
      if (col) token(add(p,"r"),chars[sep]);
      if (t.rows[i].cells[j]?.column!==col) continue;
      for (const run of children(child(cells[j++],"p"),"r")) p.appendChild(run);
    }
    tbl.before(p);
  });
  tbl.remove();
}
