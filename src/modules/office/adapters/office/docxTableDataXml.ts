import {tableDocument} from "./docxCellXml";
import {tableRefresher} from "./docxStructureXml";
import {W,attr,child,children,ensure,on,set} from "./docxTableXml";
import {add,plain} from "./docxTableTextXml";
import {calculate,expression,position,sortedRows,type Draft,type Matrix,type Value} from "./docxTableData";

const styles={tcBorders:"테두리",shd:"배경",noWrap:"줄 바꿈",tcMar:"여백",textDirection:"문자 방향",tcFitText:"텍스트 맞춤",vAlign:"세로 정렬"};
const styleKeys=Object.keys(styles) as (keyof typeof styles)[];
const has=(e:Element,k:string)=>e.getElementsByTagNameNS(W,k).length>0;
const locked=(e:Element)=>["true","1","on"].includes(attr(e,"fldLock"));
const only=(e:Element,keys:string[])=>Array.from(e.children).every(c=>c.namespaceURI===W&&keys.includes(c.localName));

// Recognize a complete, editable formula field only. Surrounding text, nested
// fields, format switches and locked results must survive unchanged.
function formulaField(tc:Element) {
  const ps=children(tc,"p"),p=ps[0];
  if (ps.length!==1||!only(tc,["tcPr","p"])) return;
  const fields=children(p,"fldSimple");
  let code="",result:Element|undefined;
  if (fields.length===1&&only(p,["pPr","fldSimple"])) {
    const f=fields[0];
    if (locked(f)||!only(f,["r"])||children(f,"r").length!==1) return;
    code=attr(f,"instr");result=child(f,"r");
  } else if (only(p,["pPr","r"])) {
    const runs=children(p,"r");
    const mark=(r:Element)=>attr(child(r,"fldChar"),"fldCharType");
    if (runs.length<5||mark(runs[0])!=="begin"||mark(runs[runs.length-3])!=="separate"||
        mark(runs[runs.length-1])!=="end"||locked(child(runs[0],"fldChar"))) return;
    const instructions=runs.slice(1,-3);
    if (instructions.some(r=>!only(r,["rPr","instrText"]))) return;
    if ([runs[0],runs[runs.length-3],runs[runs.length-1]].some(r=>!only(r,["rPr","fldChar"]))) return;
    code=instructions.flatMap(r=>children(r,"instrText")).map(e=>e.textContent).join("");
    result=runs[runs.length-2];
  }
  if (!result||!only(result,["rPr","t"])||children(result,"t").length!==1) return;
  try {expression(code);} catch {return;}
  return {code,result:child(result,"t")};
}
function blank(tc:Element) {
  const ps=children(tc,"p");
  return ps.length===1&&only(tc,["tcPr","p"])&&only(ps[0],["pPr","r"])&&
    children(ps[0],"r").every(r=>only(r,["rPr","t"])&&!r.textContent);
}
function cellValue(tc:Element):Value {
  const text=children(tc,"p").map(plain).join("\n");
  if (has(tc,"fldSimple")||has(tc,"fldChar")||has(tc,"instrText")) {
    const field=formulaField(tc);
    return field?{text,formula:field.code}:{text,blocked:true};
  }
  return {text};
}
function writeFormula(tc:Element,code:string,result:string) {
  const p=child(tc,"p"),rp=child(child(p,"r"),"rPr")??child(child(child(p,"fldSimple"),"r"),"rPr");
  for (const node of Array.from(p.children)) if (node.localName!=="pPr") node.remove();
  const f=add(p,"fldSimple");
  set(f,"instr"," "+code+" ");
  const run=add(f,"r");
  if (rp) run.appendChild(rp.cloneNode(true));
  add(run,"t").textContent=result;
}
function cell(tbl:Element,data:Matrix,id:string) {
  const {row,col}=position(id,data);
  if (data[row][col].merged) throw Error(id+" 셀은 병합되었거나 비어 있는 격자입니다.");
  const tr=children(tbl,"tr")[row];
  let start=Number(attr(child(child(tr,"trPr"),"gridBefore"),"val")||0);
  for (const tc of children(tr,"tc")) {
    if (start===col) return tc;
    start+=Number(attr(child(child(tc,"tcPr"),"gridSpan"),"val")||1);
  }
  throw Error("셀 주소를 확인하세요.");
}
function transfer(from:Element,to:Element) {
  const src=child(from,"tcPr"),dest=ensure(to,"tcPr");
  for (const k of styleKeys) {
    const style=child(src,k);
    if (style) ensure(dest,k).replaceWith(style.cloneNode(true));
    else child(dest,k)?.remove();
  }
}
type Plan={summary:string;lines:string[];apply:(tbl:Element)=>void};
export function tableDataSource(bytes:Uint8Array,selection:Parameters<typeof tableDocument>[1]) {
  const {tables,elements,selected,zip,copy}=tableDocument(bytes,selection,true);
  const refresh=tableRefresher(zip);
  const rows=elements.map(e=>children(e,"tr"));
  const matrices=tables.map((t,index):Matrix=>t.rows.map((row,r)=>{
    const tcs=children(rows[index][r],"tc");
    const values:Value[]=Array.from(t.grid,()=>({text:"",merged:true}));
    row.cells.forEach((c,j)=>{
      const tc=tcs[j];
      values[c.column]={...cellValue(tc),merged:c.span>1||has(tc,"vMerge")};
    });
    return values;
  }));
  const headers=rows.map(list=>{
    const n=list.findIndex(tr=>!on(child(child(tr,"trPr"),"tblHeader")));
    return n<0?list.length:n;
  });
  function plan(index:number,d:Draft):Plan {
    const t=tables[index],tbl=elements[index],data=matrices[index];
    if (!t||t.problem) throw Error(t?.problem||"본문 표를 선택하세요.");
    if (["ins","del","moveFrom","moveTo","sdt","pPrChange","rPrChange"].some(k=>has(tbl,k)))
      throw Error("변경 이력 또는 콘텐츠 컨트롤이 있는 표는 편집할 수 없습니다.");
    if (d.op==="sort") {
      const order=sortedRows(data,d);
      const list=rows[index];
      if (Array.from(tbl.children).some(c=>c.namespaceURI!==W||!["tblPr","tblGrid","tr"].includes(c.localName))||
          list.slice(d.start,d.end+1).some(tr=>["fldChar","fldSimple","instrText","bookmarkStart","bookmarkEnd",
            "commentRangeStart","commentRangeEnd","commentReference"].some(k=>has(tr,k))))
        throw Error("책갈피, 메모 또는 필드가 있는 행은 정렬 범위에서 제외하세요.");
      if (d.start<headers[index]) throw Error("반복 머리글은 정렬 범위에서 제외하세요.");
      const lines=order.map((r,i)=>(r+1)+"행 → "+(d.start+i+1)+"행   "+data[r].map(v=>v.text).join("  ·  "));
      return {summary:order.length+"개 행 정렬",lines,apply(target){
        const current=children(target,"tr"),after=current[d.end].nextSibling;
        for (const r of order) target.insertBefore(current[r],after);
        refresh(target);
      }};
    }
    const target=d.target.trim().toUpperCase();
    if (d.op==="style") {
      const source=d.source.trim().toUpperCase();
      const from=cell(tbl,data,source);
      cell(tbl,data,target);
      if (source===target) throw Error("원본과 대상 셀을 다르게 지정하세요.");
      const keys=styleKeys.filter(k=>child(child(from,"tcPr"),k));
      if (!keys.length) throw Error("원본 셀에 직접 지정된 셀 서식이 없습니다.");
      return {summary:source+" → "+target+" 셀 서식 복사",lines:[keys.map(k=>styles[k]).join(" · "),
        "원본에 없는 셀 서식은 대상에서 해제합니다. 내용과 너비는 유지합니다."],
        apply(table){transfer(cell(table,data,source),cell(table,data,target));}};
    }
    const values=data.slice();
    let code="";
    if (d.op!=="recalc") {
      const tc=cell(tbl,data,target);
      if (!blank(tc)&&!formulaField(tc)) throw Error("빈 셀 또는 지원하는 수식이 있는 셀을 대상으로 선택하세요.");
      const {row,col}=position(target,data);
      const parsed=expression("="+d.op+"("+d.range+")");
      code="="+parsed.op+"("+parsed.range+")";
      values[row]=data[row].slice();
      values[row][col]={text:"",formula:code};
    }
    const results=calculate(values);
    const lines=Array.from(results,([id,n])=>{
      const {row,col}=position(id,data);
      return id+"  "+values[row][col].formula!.trim()+"  →  "+n;
    });
    return {summary:results.size+"개 수식 계산",lines,apply(table){
      for (const [id,n] of results) {
        const tc=cell(table,data,id);
        if (code&&id===target) writeFormula(tc,code,n);
        else formulaField(tc)!.result.textContent=n;
      }
    }};
  }
  return {tables,selected,headers,matrices,plan,
    createCopy(index:number,d:Draft) {return copy(index,plan(index,d).apply);}};
}
export type TableDataSource=ReturnType<typeof tableDataSource>;
