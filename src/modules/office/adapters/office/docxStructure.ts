import type {SizeTable} from "./docxCellSize";

export const actions={rows:"행 복제",cols:"열 복제",range:"셀 영역 선택",row:"행 전체 선택",
  column:"열 전체 선택",all:"표 전체 선택",split:"표 나누기",join:"표 결합",from:"텍스트를 표로 변환",to:"표를 텍스트로 변환"};
export type Action=keyof typeof actions;
export const commands=Object.keys(actions) as Action[];
export const selecting=(a:Action)=>a==="range"||a==="row"||a==="column"||a==="all";
export const delimiters={tab:"탭",comma:"쉼표",pipe:"세로줄"};
export type Separator=keyof typeof delimiters;
export const chars={tab:"\t",comma:",",pipe:"|"};
export type Range={top:number;bottom:number;left:number;right:number};
export type Request=Range & {action:Action;separator:Separator;start:number;end:number};
export function initialRange(t:SizeTable,row:number,index:number):Range {
  const cell=t.rows[row].cells[index],top=Number(cell.key.split(".")[0]);
  let bottom=row;
  while (t.rows[bottom+1]?.cells.some(c=>c.key===cell.key)) bottom++;
  return {top,bottom,left:cell.column,right:cell.column+cell.span-1};
}
function bounds(a:number,b:number,n:number) {
  if (!Number.isInteger(a)||!Number.isInteger(b)||a<0||b>=n||a>b)
    throw Error("시작과 끝 위치를 순서대로 선택하세요.");
}
export function area(t:SizeTable,action:Action,r:Range):Range {
  if (t.problem) throw Error(t.problem);
  const nr=t.rows.length,nc=t.grid.length;
  const full={top:0,bottom:nr-1,left:0,right:nc-1};
  if (action==="all"||action==="join"||action==="to") return full;
  const result={...full};
  if (action==="range"||action==="row"||action==="rows"||action==="split") {
    if (action==="split"&&r.top===0) throw Error("두 번째 행부터 새 표를 시작할 수 있습니다.");
    result.top=r.top;
    result.bottom=action==="split"?nr-1:r.bottom;
    bounds(result.top,result.bottom,nr);
  }
  if (action==="range"||action==="column"||action==="cols") {
    result.left=r.left;result.right=r.right;
    bounds(result.left,result.right,nc);
  }
  const {top,bottom,left,right}=result;
  const continued=new Set(t.rows[bottom+1]?.cells.map(c=>c.key));
  for (let i=top;i<=bottom;i++) {
    const cells=t.rows[i].cells;
    if (action==="cols"&&(cells[0].column>left||cells[cells.length-1].column+cells[cells.length-1].span<=right))
      throw Error("모든 행에 해당 열이 있어야 복제할 수 있습니다.");
    for (const c of cells) {
      if (c.column>right||c.column+c.span<=left) continue;
      if (c.column<left||c.column+c.span-1>right)
        throw Error("가로 병합 셀이 잘립니다. 병합된 열을 모두 포함하세요.");
      if (Number(c.key.split(".")[0])<top||(i===bottom&&continued.has(c.key)))
        throw Error("세로 병합 셀이 잘립니다. 병합된 행을 모두 포함하세요.");
    }
  }
  return result;
}

export function dimensions(lines:string[],sep:Separator) {
  if (!lines.length) throw Error("변환할 본문 문단을 선택하세요.");
  const cols=lines[0].split(chars[sep]).length;
  if (lines.some(s=>s.split(chars[sep]).length!==cols))
    throw Error("문단마다 구분자로 나눈 열 수가 다릅니다.");
  if (cols>63) throw Error("한 표에 최대 63열까지 변환할 수 있습니다.");
  return {rows:lines.length,cols};
}
export function selectionText(t:SizeTable,r:Range,content:string[][],sep:Separator) {
  const out:string[]=[];
  for (let i=r.top;i<=r.bottom;i++) {
    const row:string[]=Array(r.right-r.left+1).fill("");
    t.rows[i].cells.forEach((c,j)=>{
      if (c.column>=r.left&&c.column<=r.right) row[c.column-r.left]=content[i][j];
    });
    out.push(row.join(chars[sep]));
  }
  return out.join("\n");
}
