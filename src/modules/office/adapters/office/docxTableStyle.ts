import type {SizeTable} from "./docxCellSize";

export const labels={
  firstCol:"첫 열",lastCol:"마지막 열",lastRow:"마지막 행",band1Horz:"홀수 행",band2Horz:"짝수 행",
  band1Vert:"홀수 열",band2Vert:"짝수 열",nwCell:"왼쪽 위",seCell:"오른쪽 아래",firstRow:"첫 행"
};
export type Region=keyof typeof labels;
export const regions=Object.keys(labels) as Region[];
export type Fills=Partial<Record<Region,string>>;
export type Design={fills:Fills;rows:string;cols:string;keep?:Partial<Look>};
export const palettes=[
  {name:"바다",colors:["BFDBFE","BAE6FD","93C5FD","EFF6FF","DBEAFE","E0F2FE","F0F9FF","60A5FA","7DD3FC","A5D8FF"]},
  {name:"숲",colors:["BBF7D0","99F6E4","86EFAC","F0FDF4","DCFCE7","CCFBF1","F0FDFA","4ADE80","5EEAD4","A7F3D0"]},
  {name:"노을",colors:["FED7AA","FECDD3","FDBA74","FFF7ED","FFEDD5","FFE4E6","FFF1F2","FB923C","FDA4AF","FDE68A"]}
];
export function validDesign(d:Design) {
  if (![d.rows,d.cols].every(n=>/^[0-3]$/.test(n)))
    throw Error("행과 열의 밴드 크기는 0~3 사이의 정수로 입력하세요.");
  for (const rgb of Object.values(d.fills))
    if (!/^[0-9A-F]{6}$/i.test(rgb)) throw Error("셀 배경색을 확인하세요.");
}
export function changed(a:Design,b:Design) {
  return a.rows!==b.rows||a.cols!==b.cols||regions.some(k=>a.fills[k]!==b.fills[k]);
}
export const lookKeys=["firstRow","lastRow","firstColumn","lastColumn","noHBand","noVBand"] as const;
export type Look=Record<typeof lookKeys[number],boolean>;
export function look(d:Design):Look {
  const f=d.fills,k=d.keep;
  return {firstRow:!!(k?.firstRow||f.firstRow||f.nwCell),lastRow:!!(k?.lastRow||f.lastRow||f.seCell),
    firstColumn:!!(k?.firstColumn||f.firstCol||f.nwCell),lastColumn:!!(k?.lastColumn||f.lastCol||f.seCell),
    noHBand:!Number(d.rows)||!(k?.noHBand===false||f.band1Horz||f.band2Horz),
    noVBand:!Number(d.cols)||!(k?.noVBand===false||f.band1Vert||f.band2Vert)};
}
export function mask(flags:Look,old:string) {
  const keep=(parseInt(old,16)||0)&0xf81f;
  return lookKeys.reduce((n,k,i)=>flags[k]?n|(32<<i):n,keep).toString(16).padStart(4,"0").toUpperCase();
}
export const cnfKeys=["firstRow","lastRow","firstColumn","lastColumn","oddVBand","evenVBand",
  "oddHBand","evenHBand","firstRowFirstColumn","firstRowLastColumn","lastRowFirstColumn","lastRowLastColumn"];

// Use grid coordinates, not physical cell indices. A merged region is one
// logical cell, including the last row of a vertical span.
export function rowFlags(d:Design,i:number,count:number) {
  const flags=look(d);
  const first=flags.firstRow&&i===0,last=flags.lastRow&&i===count-1;
  const band=flags.noHBand||first||last?-1:Math.floor((i-Number(flags.firstRow))/Number(d.rows))%2;
  return [first,last,false,false,false,false,band===0,band===1,false,false,false,false];
}
export function layout(table:SizeTable,d:Design) {
  validDesign(d);
  const flags=look(d),f=d.fills;
  const bottom=new Map<string,number>();
  table.rows.forEach((r,i)=>r.cells.forEach(c=>bottom.set(c.key,i)));
  return table.rows.map((r,i)=>r.cells.map(c=>{
    const row=Number(c.key.split(".")[0]),end=bottom.get(c.key)!;
    const first=flags.firstRow&&row===0,last=flags.lastRow&&end===table.rows.length-1;
    const left=flags.firstColumn&&c.column===0,right=flags.lastColumn&&c.column+c.span===table.grid.length;
    const h=flags.noHBand||first||last?-1:Math.floor((row-Number(flags.firstRow))/Number(d.rows))%2;
    const v=flags.noVBand||left||right?-1:Math.floor((c.column-Number(flags.firstColumn))/Number(d.cols))%2;
    const bits=[first,last,left,right,v===0,v===1,h===0,h===1,first&&left,first&&right,last&&left,last&&right];
    // Office applies column banding after row banding and corners last.
    const matches:Region[]=[];
    if (h!==-1) matches.push(h?"band2Horz":"band1Horz");
    if (v!==-1) matches.push(v?"band2Vert":"band1Vert");
    if (left) matches.push("firstCol");
    if (right) matches.push("lastCol");
    if (first) matches.push("firstRow");
    if (last) matches.push("lastRow");
    if (first&&left) matches.push("nwCell");
    if (last&&right) matches.push("seCell");
    const region=matches.reverse().find(k=>f[k]);
    return {bits,region,fill:region?f[region]:undefined,rowSpan:row===i?end-row+1:0};
  }));
}
