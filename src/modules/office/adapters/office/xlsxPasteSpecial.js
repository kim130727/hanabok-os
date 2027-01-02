import {strToU8} from "fflate";
import {openSheet} from "./xlsxRangeParts.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {pasteStyles} from "./xlsxCellStyle.js";
import {address,escapeText,pasteWidths,pasteValidation,pasteNotes} from "./xlsxPasteParts.js";
import {scan,transferCells,copyContent,recalculate,saveChanges} from "./xlsxCellTransfer.js";

export const pasteModes=[
  ["add","더하기"],["subtract","빼기"],["multiply","곱하기"],["divide","나누기"],
  ["values","값과 숫자 형식"],["formulas","수식과 숫자 형식"],["widths","열 너비"],
  ["noBorders","테두리 제외"],["notes","메모만"],["validation","유효성 검사만"]
];
const operators={add:"+",subtract:"-",multiply:"*",divide:"/"};

export function pastePlan({source:input,destination,mode}) {
  if (!pasteModes.some(([key])=>mode===key)) throw Error("붙여넣을 항목을 선택하세요.");
  const source=rectangle(input),start=rectangle(destination);
  if (source.count>4096 || start.count>4096) throw Error("선택 붙여넣기는 최대 4,096셀까지 가능합니다.");
  const target=start.count===1?rectangle(start.a1+":"+address(start.top+source.rows-1,start.left+source.cols-1)):start;
  if (target.rows%source.rows || target.cols%source.cols)
    throw Error("대상은 시작 셀 하나 또는 원본 크기의 배수로 선택하세요.");
  const pairs=[];
  for (let row=0;row<target.rows;row++) for (let col=0;col<target.cols;col++) {
    pairs.push({from:{row:source.top+row%source.rows,col:source.left+col%source.cols},
      to:{row:target.top+row,col:target.left+col}});
  }
  return {source,target,pairs};
}

function arithmetic(mode,dest,src,formula,p) {
  function operand(cell,expr) {
    if (expr) return "("+expr+")";
    if (cell.is || !["n",undefined].includes(cell.attrs.t)) throw Error("연산에는 숫자 셀을 선택하세요.");
    const value=Number(cell.v?.text??0);
    if (!Number.isFinite(value)) throw Error("계산할 숫자를 확인하세요.");
    return value;
  }
  const a=operand(dest,dest.f?.text),b=operand(src,formula);
  if (typeof a==="string" || typeof b==="string")
    return {body:"<"+p+"f>"+escapeText(a+operators[mode]+b)+"</"+p+"f>"};
  if (mode==="divide" && b===0) return {type:"e",body:"<"+p+"v>#DIV/0!</"+p+"v>"};
  const result=mode==="add"?a+b:mode==="subtract"?a-b:mode==="multiply"?a*b:a/b;
  if (!Number.isFinite(result)) throw Error("연산 결과가 숫자 범위를 벗어납니다.");
  return {body:"<"+p+"v>"+result+"</"+p+"v>"};
}

function pasteCells(sheet,plan,mode,translate,put) {
  const math=Object.hasOwn(operators,mode);
  const styles=math?null:pasteStyles(sheet);
  const xml=transferCells(sheet,plan,put,()=>({xml,src,dest,p,from,to})=>{
    const formula=src.f && mode!=="values"?translate(src.f.text,from,to):null;
    if (math) return arithmetic(mode,dest,src,formula,p);
    const s=styles.combine(src.style,dest.style,mode==="noBorders");
    return {...copyContent(xml,src,p,formula),s};
  });
  styles?.finish(put);
  return xml;
}

export async function pasteSpecial(bytes,name,request) {
  const plan=pastePlan(request),{mode}=request;
  let sheet=openSheet(bytes,name);
  const changes=new Map();
  const put=(path,xml)=>changes.set(path,strToU8(xml));
  const cells=!["widths","notes","validation"].includes(mode);
  if (!cells) scan(sheet.xml,plan,mode);
  let engine,book;
  if (cells || mode==="validation") {
    engine=await import("@betteroffice/xlsx");
    await engine.initWasm();
  }
  if (mode==="values") {
    const lookup=scan(sheet.xml,plan,mode);
    if (plan.pairs.some(({from})=>lookup(from).f)) sheet=openSheet(recalculate(engine,bytes),name);
  }
  function translate(formula,from,to) {
    book??=engine.openWorkbook(bytes);
    const [result]=engine.translateFormulasOn(book,[{formula,from,to}]);
    if (!result.ok) throw Error("참조를 변환할 수 없습니다. "+result.error);
    return result.formula;
  }
  try {
    if (mode==="widths") put(sheet.path,pasteWidths(sheet.xml,plan));
    else if (mode==="notes") pasteNotes(sheet,plan,put);
    else if (mode==="validation") put(sheet.path,pasteValidation(sheet.xml,plan,translate));
    else {
      let xml=pasteCells(sheet,plan,mode,translate,put);
      if (mode==="noBorders") {
        xml=pasteValidation(xml,plan,translate,true);
        pasteNotes(sheet,plan,put,true);
      }
      put(sheet.path,xml);
    }
  } finally {book?.dispose();}
  const result=saveChanges(sheet,changes);
  return cells?recalculate(engine,result):result;
}
