export const modes={wrapSquare:"사각형",wrapTopAndBottom:"위아래",wrapTight:"밀착",wrapThrough:"통과"};
export const sides={bothSides:"양쪽",left:"왼쪽만",right:"오른쪽만",largest:"넓은 쪽"};
export const gaps={distT:"위쪽",distB:"아래쪽",distL:"왼쪽",distR:"오른쪽"};
export type Gap=keyof typeof gaps;
export type Mode=keyof typeof modes;
export type Side=keyof typeof sides;
export type Point={x:number;y:number};
export type Draft={mode:Mode;side:Side;gap:Record<Gap,string>;points:Point[]};
export const keys=Object.keys(gaps) as Gap[];
export const size=21600;
export const rectangle:Point[]=[{x:0,y:0},{x:0,y:size},{x:size,y:size},{x:size,y:0}];
export const contour=(mode:Mode)=>mode==="wrapThrough"||mode==="wrapTight";
export function distance(value:string) {
  const emu=Math.round(Number(value)*12700);
  if (!value.trim()||!Number.isFinite(emu)||Number(value)<0||emu>4294967295)
    throw Error("감싸기 거리에 0 이상의 유효한 pt 값을 입력하세요.");
  return emu;
}
export function sameShape(a:Point[],b:Point[]) {
  return a.length===b.length&&a.every((p,i)=>p.x===b[i].x&&p.y===b[i].y);
}
export function changed(a:Draft,b:Draft) {
  return a.mode!==b.mode||a.mode!=="wrapTopAndBottom"&&a.side!==b.side||
    keys.some(k=>distance(a.gap[k])!==distance(b.gap[k]))||contour(b.mode)&&!sameShape(a.points,b.points);
}
const cross=(a:Point,b:Point,c:Point)=>(b.x-a.x)*(c.y-a.y)-(b.y-a.y)*(c.x-a.x);
function intersects(a:Point,b:Point,c:Point,d:Point) {
  for (const k of ["x","y"] as const) {
    if (Math.max(a[k],b[k])<Math.min(c[k],d[k])||Math.max(c[k],d[k])<Math.min(a[k],b[k])) return false;
  }
  return cross(a,b,c)*cross(a,b,d)<=0&&cross(c,d,a)*cross(c,d,b)<=0;
}
export function validate(d:Draft) {
  if (!Object.hasOwn(modes,d.mode)||!Object.hasOwn(sides,d.side)) throw Error("감싸기 방식을 선택하세요.");
  keys.forEach(k=>distance(d.gap[k]));
  if (!contour(d.mode)) return;
  const points=d.points,n=points.length;
  if (n<3||n>256) throw Error("윤곽점은 3~256개로 지정하세요.");
  for (const {x,y} of points) {
    if (![x,y].every(v=>Number.isInteger(v)&&Math.abs(v)<=2147483647))
      throw Error("윤곽점의 좌표를 확인하세요.");
  }
  let area=0;
  for (let i=0;i<n;i++) {
    const a=points[i],b=points[(i+1)%n],prev=points[(i+n-1)%n];
    if (a.x===b.x&&a.y===b.y) throw Error("겹친 윤곽점을 이동하거나 삭제하세요.");
    if (cross(prev,a,b)===0&&(prev.x-a.x)*(b.x-a.x)+(prev.y-a.y)*(b.y-a.y)>0)
      throw Error("윤곽선이 겹치지 않도록 점을 이동하세요.");
    area+=a.x*b.y-b.x*a.y;
    for (let j=i+2;j<n;j++) {
      if (i===0&&j===n-1) continue;
      if (intersects(a,b,points[j],points[(j+1)%n])) throw Error("윤곽선이 교차하지 않도록 점을 이동하세요.");
    }
  }
  if (!area) throw Error("윤곽에 면적이 필요합니다.");
}
export function insertPoint(points:Point[],i:number) {
  const a=points[i],b=points[(i+1)%points.length];
  return [...points.slice(0,i+1),{x:Math.round((a.x+b.x)/2),y:Math.round((a.y+b.y)/2)},...points.slice(i+1)];
}

// Horizontal scan through a wrap polygon. Tight uses the outer silhouette,
// while through can also place text in open spaces between intersections.
export function intervals(d:Draft,y:number,width:number,left:number,right:number) {
  if (d.mode==="wrapTopAndBottom") return [];
  const cuts:number[]=[];
  if (contour(d.mode)) {
    d.points.forEach((a,i)=>{
      const b=d.points[(i+1)%d.points.length];
      if ((a.y>y)!==(b.y>y)) cuts.push(a.x+(y-a.y)*(b.x-a.x)/(b.y-a.y));
    });
    cuts.sort((a,b)=>a-b);
  } else cuts.push(0,size);
  if (!cuts.length) return [[0,width]];
  const offset=(v:number)=>left+v*(right-left)/size;
  const start=offset(cuts[0]),end=offset(cuts[cuts.length-1]);
  const out:number[][]=[];
  if (d.side==="bothSides"||d.side==="left"||(d.side==="largest"&&start>=width-end)) out.push([0,start]);
  if (d.mode==="wrapThrough"&&d.side==="bothSides")
    for(let i=1;i+1<cuts.length;i+=2) out.push([offset(cuts[i]),offset(cuts[i+1])]);
  if (d.side==="bothSides"||d.side==="right"||(d.side==="largest"&&start<width-end)) out.push([end,width]);
  return out;
}
