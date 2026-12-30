import {tableDocument,structureGrid} from "./docxCellXml";
import {W,attr,child,children,set,val} from "./docxTableXml";
import {parse} from "./docxSettingsXml";
import {layout,look} from "./docxTableStyle";
import {readDesign,writeFlags} from "./docxTableStyleXml";
import {area,selecting,selectionText,type Range,type Request} from "./docxStructure";
import {plain,cloneWithoutIds,paragraphs,fromText,toText,checkText} from "./docxTableTextXml";
import type {SizeTable} from "./docxCellSize";

function safe(tbl:Element) {
  if (child(child(tbl,"tblPr"),"tblpPr")) throw Error("부동 표는 본문 표로 전환한 뒤 편집하세요.");
  for (const el of [tbl,...Array.from(tbl.getElementsByTagName("*"))]) {
    if (el.namespaceURI!==W||/Range(Start|End)$/.test(el.localName)||
      ["bookmarkStart","bookmarkEnd","commentReference","footnoteReference","endnoteReference","sdt",
        "ins","del","moveFrom","moveTo","drawing","object","pict","fldChar","fldSimple","instrText","sectPr","altChunk","customXml","pPrChange","rPrChange"].includes(el.localName))
      throw Error("책갈피, 변경 기록, 필드 또는 개체가 있는 표는 구조 변경을 지원하지 않습니다.");
  }
}
function partner(tbl:Element) {
  const after=tbl.nextElementSibling;
  const gap=after?.namespaceURI===W&&after.localName==="p"&&!after.children.length?after:null;
  const next=gap?gap.nextElementSibling:after;
  if (next?.namespaceURI!==W||next.localName!=="tbl")
    throw Error("바로 다음 표와 결합할 수 있습니다. 사이에는 빈 문단 하나만 허용됩니다.");
  safe(next);
  for (const k of ["tblGrid","tblPr"]) {
    const a=child(tbl,k),b=child(next,k);
    if (a?!a.isEqualNode(b??null):!!b) throw Error("두 표의 격자, 열 너비와 표 속성이 일치해야 합니다.");
  }
  return {next,gap};
}
function split(tbl:Element,top:number) {
  const target=cloneWithoutIds(tbl,false);
  for (const k of ["tblPr","tblGrid"]) {
    const node=child(tbl,k);
    if (node) target.appendChild(node.cloneNode(true));
  }
  for (const tr of children(tbl,"tr").slice(top)) target.appendChild(tr);
  tbl.after(tbl.ownerDocument.createElementNS(W,"w:p"),target);
  return target;
}
function duplicateColumns(tbl:Element,t:SizeTable,r:Range) {
  const grid=child(tbl,"tblGrid"),cols=children(grid,"gridCol");
  const extra=t.grid.slice(r.left,r.right+1).reduce((n,w)=>n+w,0);
  const total=t.grid.reduce((n,w)=>n+w,0);
  cols[r.right].after(...cols.slice(r.left,r.right+1).map(c=>cloneWithoutIds(c)));
  // Fit the expanded grid into the original preferred table width.
  const factor=total>0?total/(total+extra):1;
  function scale(e:Element,k:string) {
    const v=attr(e,k);
    if (/^\d+$/.test(v)&&Number(v)>0) set(e,k,Math.max(1,Math.round(Number(v)*factor)));
    else if (/^\d+(\.\d+)?%$/.test(v)) set(e,k,(parseFloat(v)*factor).toFixed(3)+"%");
  }
  for (const c of children(grid,"gridCol")) scale(c,"w");
  children(tbl,"tr").forEach((tr,i)=>{
    const cells=t.rows[i].cells,tc=children(tr,"tc");
    const first=cells.findIndex(c=>c.column===r.left);
    const last=cells.findIndex(c=>c.column+c.span-1===r.right);
    tc[last].after(...tc.slice(first,last+1).map(c=>cloneWithoutIds(c)));
    for (const cell of children(tr,"tc")) {
      const w=child(child(cell,"tcPr"),"tcW");
      if (w&&["dxa","pct"].includes(attr(w,"type"))) scale(w,"w");
    }
  });
}
export function tableRefresher(zip:ReturnType<typeof tableDocument>["zip"]) {
  const data=zip.readEntryBytes("word/styles.xml");
  const styles=data?children(parse(data,"styles").documentElement,"style"):[];
  return (tbl:Element)=>{
    const grid=structureGrid(tbl),props=child(tbl,"tblPr");
    if (!child(props,"tblLook")&&!tbl.getElementsByTagNameNS(W,"cnfStyle").length) return;
    if (children(tbl,"tr").some(tr=>child(child(tr,"tblPrEx"),"tblLook")))
      throw Error("행별로 다른 표 스타일 적용 범위를 확인하세요.");
    const id=val(props,"tblStyle");
    const design=readDesign(tbl,styles.find(s=>attr(s,"type")==="table"&&attr(s,"styleId")===id));
    writeFlags(tbl,design,layout(grid,design),look(design));
  };
}
export function structureSource(bytes:Uint8Array,selection:Parameters<typeof tableDocument>[1]) {
  const {body,copyBody,zip,elements,tables,selected}=tableDocument(bytes,selection,true,true);
  const refresh=tableRefresher(zip);
  const lines=Array.from(body.children).flatMap((p,i)=>p.namespaceURI===W&&p.localName==="p"?
    [{i,label:plain(p).slice(0,50)||"빈 문단",id:p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")}]:[]);
  const matches=lines.filter(l=>selection?.paraId?l.id===selection.paraId:
    selection?.paragraphText&&plain(body.children[l.i])===selection.paragraphText);
  const start=matches.length===1?matches[0].i:lines[0]?.i??-1;
  const content=elements.map(tbl=>children(tbl,"tr").map(tr=>children(tr,"tc").map(tc=>children(tc,"p").map(plain).join("\n"))));
  function inspect(index:number,d:Request) {
    if (d.action==="from") {
      const p=paragraphs(body,d.start,d.end,d.separator);
      return {description:p.rows+"행 × "+p.cols+"열 표로 변환",text:p.lines.join("\n")};
    }
    const t=tables[index],tbl=elements[index];
    if (!t) throw Error("본문 표를 선택하세요.");
    const r=area(t,d.action,d);
    const rows=r.bottom-r.top+1,cols=r.right-r.left+1;
    const text=selectionText(t,r,content[index],d.separator);
    if (selecting(d.action)) return {description:rows+"행 × "+cols+"열 선택",text};
    safe(tbl);
    switch (d.action) {
      case "rows":return {description:(r.bottom+1)+"행 아래에 "+rows+"개 행 복제",text};
      case "cols":
        if (t.grid.length+cols>63) throw Error("복제 후 열 수가 63개를 넘습니다.");
        return {description:(r.right+1)+"열 오른쪽에 "+cols+"개 열 복제",text};
      case "split":return {description:r.top+"행과 "+rows+"행으로 나누기",text};
      case "join":{
        partner(tbl);
        const next=tables[index+1];
        if (next.problem) throw Error(next.problem);
        const more=selectionText(next,area(next,"all",d),content[index+1],d.separator);
        return {description:"다음 표와 결합 · 총 "+(rows+next.rows.length)+"행",text:text+"\n"+more};
      }
      case "to":
        checkText(tbl,d.separator);
        return {description:rows+"개 문단으로 변환 · 병합된 나머지 칸은 비워 둡니다.",text};
      default:throw Error("작업을 선택하세요.");
    }
  }
  return {tables,selected,lines,start,inspect,
    createCopy(index:number,d:Request) {
      inspect(index,d);
      if (selecting(d.action)) throw Error("선택한 내용을 복사하거나 작업을 선택하세요.");
      return copyBody(b=>{
        if (d.action==="from") return fromText(b,d.start,d.end,d.separator);
        const tbl=children(b,"tbl")[index];
        const t=tables[index],r=area(t,d.action,d);
        if (d.action==="to") return toText(tbl,t,d.separator);
        if (d.action==="rows") {
          const rows=children(tbl,"tr");
          rows[r.bottom].after(...rows.slice(r.top,r.bottom+1).map(tr=>cloneWithoutIds(tr)));
        } else if (d.action==="cols") duplicateColumns(tbl,t,r);
        else if (d.action==="split") refresh(split(tbl,r.top));
        else if (d.action==="join") {
          const {next,gap}=partner(tbl);
          for (const tr of children(next,"tr")) tbl.appendChild(tr);
          gap?.remove();next.remove();
        }
        refresh(tbl);
      });
    }};
}
