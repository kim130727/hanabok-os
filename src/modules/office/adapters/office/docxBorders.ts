import type {SizeTable} from "./docxCellSize";

export const sides={top:"위쪽",bottom:"아래쪽",left:"왼쪽",right:"오른쪽",tl2br:"대각선 ↘",tr2bl:"대각선 ↗"};
export type Side=keyof typeof sides;
export const edges=Object.keys(sides) as Side[];
const opposite:Partial<Record<Side,Side>>={top:"bottom",bottom:"top",left:"right",right:"left"};
export const styles:Record<string,string>={single:"실선",double:"이중선",dotted:"점선",dashed:"파선",nil:"선 없음"};
export type Line={style:string;pt:string;color:string;theme:string};
export const blank:Line={style:"nil",pt:"0.5",color:"auto",theme:""};
export type Draft=Partial<Record<Side,Line>>;
export type Point={row:number;cell:number};
export type Face=Point & {side:Side};
export type Segment={face:Face;other?:Face;separate?:boolean;partial?:boolean};

export function validate(line:Line) {
  if (!Object.hasOwn(styles,line.style)) throw Error("지원하는 선 종류를 선택하세요.");
  if (line.style==="nil") return;
  const width=Number(line.pt)*8;
  if (!Number.isInteger(width)||width<2||width>96) throw Error("굵기를 0.25~12pt 사이에서 0.125pt 단위로 입력하세요.");
  if ((line.theme&&!/^accent[1-6]$/.test(line.theme))||!(line.color==="auto"||/^[0-9a-f]{6}$/i.test(line.color)))
    throw Error("테마색 또는 선 색을 확인하세요.");
}

// Word gives dotted and dashed a constant weight. For ties the earlier style wins.
const order=("single thick double dotted dashed dotDash dotDotDash triple thinThickSmallGap thickThinSmallGap "+
  "thinThickThinSmallGap thinThickMediumGap thickThinMediumGap thinThickThinMediumGap thinThickLargeGap "+
  "thickThinLargeGap thinThickThinLargeGap wave doubleWave dashSmallGap dashDotStroked threeDEmboss threeDEngrave outset inset").split(" ");
function weight(line:Line,rank:number) {
  if (rank===3||rank===4) return 1;
  return (rank<3?rank+1:rank+3)*Number(line.pt)*8;
}
function brightness(color:string) {
  const n=parseInt(color==="auto"?"000000":color,16);
  const r=n>>16,g=(n>>8)&255,b=n&255;
  return [r+2*g+b,b+2*g,g];
}
export function winner(a:Line,b:Line) {
  if (a.style==="nil"||b.style==="none") return a;
  if (b.style==="nil"||a.style==="none") return b;
  const i=order.indexOf(a.style),j=order.indexOf(b.style);
  const diff=weight(a,i)-weight(b,j);
  if (diff) return diff>0?a:b;
  if (i!==j) return i<j?a:b;
  const x=brightness(a.color),y=brightness(b.color);
  for (let k=0;k<x.length;k++) if (x[k]!==y[k]) return x[k]<y[k]?a:b;
  return a;
}

// A vertical merge has a physical left/right border on each row, but just
// one top and one bottom. A horizontal span may touch several narrower cells.
export function segments(table:SizeTable,p:Point,side:Side):Segment[] {
  const {rows,gap}=table,cell=rows[p.row]?.cells[p.cell];
  if (table.problem||!cell) throw Error(table.problem||"셀을 선택하세요.");
  const reverse=opposite[side];
  const start=Number(cell.key.split(".")[0]),end=cell.column+cell.span;
  const result:Segment[]=[];
  if (!reverse) return [{face:{row:start,cell:rows[start].cells.findIndex(c=>c.key===cell.key),side}}];
  const horizontal=side==="top"||side==="bottom";
  for (let row=start;row<rows.length;row++) {
    const index=rows[row].cells.findIndex(c=>c.key===cell.key);
    if (index<0) break;
    if (side==="top"&&row!==start) break;
    if (side==="bottom"&&rows[row+1]?.cells.some(c=>c.key===cell.key)) continue;
    const face={row,cell:index,side};
    const next=row+(horizontal?(side==="top"?-1:1):0);
    const count=result.length;
    rows[next]?.cells.forEach((c,k)=>{
      const last=c.column+c.span;
      if (horizontal?last<=cell.column||c.column>=end:side==="left"?last!==cell.column:c.column!==end) return;
      result.push({face,other:{row:next,cell:k,side:reverse},
        partial:horizontal&&(c.column<cell.column||last>end),
        separate:(rows[row].gap??gap)!==0||(rows[next].gap??gap)!==0});
    });
    if (count===result.length) result.push({face});
  }
  return result;
}

export function borderPlan(table:SizeTable,point:Point,draft:Draft,sync:boolean) {
  const changes:{face:Face;line:Line}[]=[];
  for (const side of edges) {
    const line=draft[side];
    if (!line) continue;
    validate(line);
    let previous:Face|undefined;
    for (const {face,other,partial,separate} of segments(table,point,side)) {
      if (previous!==face) changes.push({face,line});
      previous=face;
      if (!sync||!other||separate) continue;
      if (partial) throw Error("인접한 병합 셀의 변이 더 깁니다. 인접 셀 맞춤을 해제하세요.");
      changes.push({face:other,line});
    }
  }
  return changes;
}
