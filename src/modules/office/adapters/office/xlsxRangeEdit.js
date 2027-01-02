import {parseCellInput} from "./xlsxCellInput.js";
import {dateCommit,elapsedDays} from "./xlsxDates.js";
import {formulaCommit} from "./xlsxFormulaOptions.js";

const limit=4096;

function address(row,col) {
  let name="";
  for (let n=col+1;n;n=Math.floor((n-1)/26)) name=String.fromCharCode(65+(n-1)%26)+name;
  return name+(row+1);
}

export function selectionText({anchor,focus}) {
  const start=address(Math.min(anchor.row,focus.row),Math.min(anchor.col,focus.col));
  const end=address(Math.max(anchor.row,focus.row),Math.max(anchor.col,focus.col));
  return start===end?start:start+":"+end;
}

export function position(input) {
  const match=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/.exec(input);
  if (!match) throw Error("A1 또는 A1:B3 형식으로 입력하세요.");
  const row=Number(match[2])-1;
  const col=[...match[1]].reduce((n,ch)=>26*n+ch.charCodeAt(0)-64,0)-1;
  if (row>=1048576 || col>=16384) throw Error("시트 범위를 벗어난 주소입니다.");
  return {row,col};
}

export function rectangle(text) {
  const parts=text.trim().toUpperCase().split(":");
  if (/[,;\s]/.test(text.trim()) || parts.length>2)
    throw Error("불연속 범위는 한 번에 편집할 수 없습니다. 한 범위씩 선택하세요.");
  const anchor=position(parts[0]),focus=position(parts.at(-1));
  const top=Math.min(anchor.row,focus.row),left=Math.min(anchor.col,focus.col);
  const bottom=Math.max(anchor.row,focus.row),right=Math.max(anchor.col,focus.col);
  const rows=bottom-top+1,cols=right-left+1;
  return {top,left,bottom,right,rows,cols,count:rows*cols,a1:selectionText({anchor,focus})};
}

export function editSteps(sheetId,rect,action,input,separators,date1904) {
  if (rect.count>limit) throw Error("입력과 서식 지우기는 한 번에 4,096셀까지 가능합니다.");
  const target={sheetId,range:{kind:"a1",a1:rect.a1}};
  if (action==="format") return [
    {op:"setNumberFormat",target,format:"automatic"},
    {op:"patchStyle",target,patch:{clear:["bold","italic","strikethrough","fontFamily","fontSize","textColor",
      "fillColor","borders","horizontalAlignment","verticalAlignment","textWrapping"]}}
  ];
  if (action!=="fill" || !input) throw Error("입력할 값을 적어 주세요.");
  if (input.length>32767 || input.length*rect.count>1000000)
    throw Error("입력할 내용이 너무 깁니다. 범위를 줄이세요.");
  if (input.startsWith("=") && rect.count>1)
    throw Error("여러 셀에는 동일한 값만 입력할 수 있습니다. 수식 문자열 앞에는 작은따옴표를 붙이세요.");
  const value=input.replace(/\r\n?/g,"\n");
  const multi=value.includes("\n");
  const decision=value.startsWith("=") ? formulaCommit(value)
    : dateCommit(value,date1904) ?? parseCellInput(value,separators);
  if (decision.action==="refuse") throw Error(decision.message);
  const entered=decision.input??value;
  const inputs=Array.from({length:rect.rows},()=>Array(rect.cols).fill(entered));
  const steps=[{op:"setCellInputs",target,inputs}];
  if (multi) steps.push({op:"patchStyle",target,patch:{textWrapping:"wrap"}});
  if (elapsedDays(value)!==null) steps.push({op:"setNumberFormat",target,format:{type:"custom",pattern:"[h]:mm:ss"}});
  return steps;
}

// Only target stored cells, never allocate a full spreadsheet column.
// Coalesce neighbouring cells on the same line without touching gaps.
export function clearSteps(sheetId,cells,action) {
  if (!cells.length) throw Error("지울 내용이 없습니다.");
  if (cells.length>limit) throw Error("값이 있는 셀이 4,096개를 넘습니다. 변경하지 않았습니다.");
  const horizontal=action==="row";
  const line=p=>horizontal?p.row:p.col, offset=p=>horizontal?p.col:p.row;
  cells.sort((a,b)=>line(a)-line(b)||offset(a)-offset(b));
  const steps=[];
  for (let first=0;first<cells.length;) {
    let last=first;
    while (last+1<cells.length && line(cells[last+1])===line(cells[first]) &&
      offset(cells[last+1])===offset(cells[last])+1) last++;
    const a1=selectionText({anchor:cells[first],focus:cells[last]});
    const n=last-first+1;
    const values=Array.from({length:horizontal?1:n},()=>Array(horizontal?n:1).fill({kind:"empty"}));
    steps.push({op:"setCellValues",target:{sheetId,range:{kind:"a1",a1}},values});
    first=last+1;
  }
  return steps;
}
