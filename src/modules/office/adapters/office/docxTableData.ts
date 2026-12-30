export const kinds={text:"텍스트",number:"숫자",date:"날짜"};
export type Key={column:number;kind:keyof typeof kinds;desc:boolean};
export type Sort={start:number;end:number;keys:Key[]};
export type Value={text:string;merged?:boolean;formula?:string;blocked?:boolean};
export type Matrix=Value[][];
export const operations={sort:"행 정렬",SUM:"합계 (SUM)",AVERAGE:"평균 (AVERAGE)",recalc:"수식 재계산",style:"셀 서식 복사"};
export type Draft=Sort & {op:keyof typeof operations;target:string;source:string;range:string};

export function columnName(n:number) {
  let label="";
  for (let k=n+1;k>0;k=Math.floor((k-1)/26)) label=String.fromCharCode(65+(k-1)%26)+label;
  return label;
}
export const address=(r:number,c:number)=>columnName(c)+(r+1);
export function position(s:string,data:Matrix) {
  const match=/^([A-Z]{1,3})([1-9]\d*)$/.exec(s.trim().toUpperCase());
  if (!match) throw Error("셀 주소를 A1 형식으로 입력하세요.");
  const row=Number(match[2])-1;
  const col=[...match[1]].reduce((n,k)=>n*26+k.charCodeAt(0)-64,0)-1;
  if (!data[row]?.[col]) throw Error("표 범위를 벗어난 주소입니다. "+s);
  return {row,col};
}
function numberValue(s:string) {
  if (!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)$/.test(s)) return;
  const n=Number(s.replaceAll(",",""));
  if (Number.isFinite(n)&&Math.abs(n)<=Number.MAX_SAFE_INTEGER) return n;
  throw Error("계산할 수 있는 숫자 범위를 넘었습니다.");
}
function dateValue(s:string) {
  const m=/^(\d{4})([-./])\s*(\d{1,2})\2\s*(\d{1,2})\.?$/.exec(s)||
    /^(\d{4})(년)\s*(\d{1,2})월\s*(\d{1,2})일$/.exec(s);
  if (!m) return;
  const y=Number(m[1]),month=Number(m[3]),day=Number(m[4]);
  const date=new Date(Date.UTC(y,month-1,day));
  if (date.getUTCFullYear()===y&&date.getUTCMonth()+1===month&&date.getUTCDate()===day) return date.getTime();
}

export function sortedRows(data:Matrix,d:Sort) {
  if (!Number.isInteger(d.start)||!Number.isInteger(d.end)||d.start<0||d.end>=data.length||d.start>=d.end)
    throw Error("정렬할 행을 두 개 이상 순서대로 선택하세요.");
  if (!d.keys.length||d.keys.length>3||new Set(d.keys.map(k=>k.column)).size!==d.keys.length)
    throw Error("정렬 기준은 서로 다른 열로 최대 3개까지 지정하세요.");
  const collator=new Intl.Collator("ko",{sensitivity:"variant"});
  const rows=data.slice(d.start,d.end+1).map((cells,i)=>{
    const row=i+d.start;
    if (cells.some(c=>c.merged)) throw Error((row+1)+"행에 병합 셀 또는 누락된 칸이 있습니다. 정렬 범위에서 제외하세요.");
    const values=d.keys.map(({column,kind})=>{
      const cell=cells[column];
      if (!cell||!Object.hasOwn(kinds,kind)) throw Error("정렬 기준을 확인하세요.");
      const s=cell.text.trim();
      if (!s) return null;
      const v=kind==="text"?s:kind==="number"?numberValue(s):dateValue(s);
      if (v===undefined) throw Error(address(row,column)+" 셀의 "+kinds[kind]+" 형식을 확인하세요.");
      return v;
    });
    return {row,values};
  });
  return rows.sort((a,b)=>{
    for (const [i,key] of d.keys.entries()) {
      const x=a.values[i],y=b.values[i];
      if (x===y) continue;
      if (x===null||y===null) return x===null?1:-1;
      const diff=typeof x==="number"&&typeof y==="number"?x-y:collator.compare(String(x),String(y));
      if (diff) return key.desc?-diff:diff;
    }
    return a.row-b.row;
  }).map(item=>item.row);
}

export function expression(code:string) {
  const m=/^=\s*(SUM|AVERAGE)\s*\(\s*(ABOVE|BELOW|LEFT|RIGHT|[A-Z]{1,3}[1-9]\d*(?:\s*:\s*[A-Z]{1,3}[1-9]\d*)?)\s*\)$/i.exec(code.trim());
  if (!m) throw Error("SUM 또는 AVERAGE에 A1:B3 형식의 범위나 ABOVE, BELOW, LEFT, RIGHT를 사용하세요.");
  return {op:m[1].toUpperCase(),range:m[2].replace(/\s/g,"").toUpperCase()};
}
function rect(data:Matrix,r:number,c:number,range:string) {
  switch (range) {
    case "ABOVE":return [0,c,r-1,c];
    case "BELOW":return [r+1,c,data.length-1,c];
    case "LEFT":return [r,0,r,c-1];
    case "RIGHT":return [r,c+1,r,data[r].length-1];
  }
  const [start,end=start]=range.split(":");
  const a=position(start,data),b=position(end,data);
  return [a.row,a.col,b.row,b.col];
}
export function calculate(data:Matrix) {
  const results=new Map<string,string>(),active=new Set<string>();
  const cache=new Map<string,number>();
  function value(r:number,c:number):number|undefined {
    const cell=data[r][c],id=address(r,c);
    if (cell.merged||cell.blocked) throw Error(id+" 셀은 병합되었거나 지원하지 않는 필드입니다.");
    if (!cell.formula) return numberValue(cell.text.trim());
    if (active.has(id)) throw Error(id+" 셀에서 순환 참조가 발생합니다.");
    if (cache.has(id)) return cache.get(id);
    if (active.size>=128) throw Error("수식의 참조 단계가 너무 많습니다.");
    active.add(id);
    const {op,range}=expression(cell.formula);
    const [top,left,bottom,right]=rect(data,r,c,range);
    if (top>bottom||left>right) throw Error(id+" 셀의 참조 범위가 비어 있거나 순서가 잘못되었습니다.");
    let total=0,count=0;
    for (let i=top;i<=bottom;i++) for (let j=left;j<=right;j++) {
      const n=value(i,j);
      if (n!==undefined) {total+=n;count++;}
    }
    if (!count) throw Error(id+" 셀의 참조 범위에 숫자가 없습니다.");
    const n=op==="SUM"?total:total/count;
    if (!Number.isFinite(n)||Math.abs(n)>Number.MAX_SAFE_INTEGER) throw Error(id+" 셀의 계산 범위를 넘었습니다.");
    active.delete(id);
    cache.set(id,n);
    results.set(id,String(Number.isInteger(n)?n:Number(n.toPrecision(15))));
    return n;
  }
  data.forEach((row,r)=>row.forEach((cell,c)=>{if (cell.formula) value(r,c);}));
  if (!results.size) throw Error("현재 표에 재계산할 SUM 또는 AVERAGE 수식이 없습니다.");
  return results;
}
