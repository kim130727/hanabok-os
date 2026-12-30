export const widths={dxa:"고정 (pt)",pct:"백분율 (%)",auto:"자동"};
export const heights={auto:"자동",atLeast:"최소 (pt)",exact:"정확히 (pt)"};
export type Measure={type:string;value:string};
export type Cell={column:number;span:number;key:string;text:string;width:Measure};
export type SizeRow={cells:Cell[];height:Measure;reserved:number;gap?:number};
export type SizeTable={rows:SizeRow[];grid:number[];page:number;preferred:number;gap:number;indent:number;
  layout:string;title:string;problem:string};
export type SizeDraft={cells:Record<string,Measure>;rows:Record<number,Measure>;gap:string;indent:string;policy:string};
export const emptySize:SizeDraft={cells:{},rows:{},gap:"",indent:"",policy:""};

export function gridPosition(start:number,span:number,count:number) {
  if (!Number.isInteger(start)||start<0||!Number.isInteger(span)||span<1||start+span>count)
    throw Error("표 격자와 병합 범위를 확인하세요.");
  return start+span;
}

export function measureValue(text:string,percent=false,zero=false) {
  const value=Number(text)*(percent?50:20);
  if (!text.trim()||!Number.isFinite(value)||value<(zero?0:1)||value>(percent?5000:31680)||
      Math.abs(value-Math.round(value))>1e-7)
    throw Error(percent?"백분율은 0.02~100%에서 0.02% 단위로 입력하세요.":
      (zero?"0":"0.05")+"~1584pt에서 0.05pt 단위로 입력하세요.");
  return Math.round(value);
}

export function encodeSize(m:Measure,row=false) {
  if (!Object.hasOwn(row?heights:widths,m.type)) throw Error("크기 지정 방식을 선택하세요.");
  return m.type==="auto"?0:measureValue(m.value,m.type==="pct");
}

export function sizeEdited(d:SizeDraft) {
  return !!(Object.keys(d.rows).length||Object.keys(d.cells).length||d.gap!==""||d.indent!==""||d.policy);
}

export function sizePlan(table:SizeTable,d:SizeDraft) {
  if (table.problem) throw Error(table.problem);
  if (!["","autofit","fixed"].includes(d.policy)) throw Error("표의 폭 초과 방식을 선택하세요.");
  const gap=d.gap===""?table.gap:measureValue(d.gap,false,true);
  const indent=d.indent===""?table.indent:measureValue(d.indent,false,true);
  const limit=Math.min(table.page-Math.max(0,indent),table.preferred);
  if (!(limit>0)) throw Error("들여쓰기를 줄여 표가 놓일 공간을 확보하세요.");
  const overflow:number[]=[];
  for (const [i,row] of table.rows.entries()) {
    try {
      if (d.rows[i]) encodeSize(d.rows[i],true);
      if (d.gap===""&&d.indent===""&&!d.policy&&!row.cells.some(c=>d.cells[c.key])) continue;
      const spacing=(row.gap??gap)*(row.cells.length+1);
      if (spacing>=limit) throw Error("셀 간격을 줄여 본문 공간을 확보하세요.");
      let requested=row.reserved+spacing;
      for (const c of row.cells) {
        const m=d.cells[c.key]??c.width;
        const n=d.cells[c.key]?encodeSize(m):Number(m.value)*(m.type==="pct"?50:20);
        if (m.type==="pct") requested+=n*table.preferred/5000;
        if (m.type==="dxa") requested+=n;
      }
      if (Math.round(requested)>limit) overflow.push(i+1);
    } catch(err) {throw Error((i+1)+"행 · "+(err as Error).message);}
  }
  if (overflow.length&&d.policy!=="autofit")
    throw Error(overflow[0]+"행의 지정 폭과 간격이 표 너비를 넘습니다. 폭을 줄이거나 자동 맞춤을 선택하세요.");
  return {gap,indent,limit,overflow};
}
