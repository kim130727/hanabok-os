export const kinds = {
  line:["직선","docx.501","M0 0L100 100"],
  roundRect:["둥근 사각형","docx.502","M16 0H84Q100 0 100 16V84Q100 100 84 100H16Q0 100 0 84V16Q0 0 16 0Z"],
  triangle:["삼각형","docx.503","M50 0L100 100H0Z"],
  diamond:["마름모","docx.504","M50 0L100 50 50 100 0 50Z"],
  wedgeRoundRectCallout:["말풍선","docx.505","M14 0H86Q100 0 100 14V62Q100 76 86 76H42L25 100 28 76H14Q0 76 0 62V14Q0 0 14 0Z"],
  rightArrow:["블록 화살표","docx.506","M0 25H60V0L100 50 60 100V75H0Z"],
  freeform:["자유형","docx.507","M0 25L35 0 100 36 72 100 18 85Z"],
} as const;
export type Kind=keyof typeof kinds;
export const keys=Object.keys(kinds) as Kind[];
export const alignments={t:"위쪽",ctr:"가운데",b:"아래쪽"};
export const margins={lIns:"왼쪽",rIns:"오른쪽",tIns:"위쪽",bIns:"아래쪽"};
export const sides=Object.keys(margins) as (keyof typeof margins)[];
export type Box={align:keyof typeof alignments;inset:Record<keyof typeof margins,string>};
export const defaultBox:Box={align:"ctr",inset:{lIns:"7.2",rIns:"7.2",tIns:"3.6",bIns:"3.6"}};
export type Point={x:number;y:number};
export type Shape={
  kind:Kind;w:string;h:string;x:string;y:string;label:string;
  points:Point[];closed:boolean;flip:boolean;box:Box;
};
export const initial:Shape={
  kind:"roundRect",w:"144",h:"72",x:"0",y:"0",label:"",box:defaultBox,
  points:[{x:0,y:25},{x:35,y:0},{x:100,y:36},{x:72,y:100},{x:18,y:85}],closed:true,flip:false,
};

export function emu(raw:string,negative=false) {
  const n=Math.round(Number(raw)*12700);
  if (!/^-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)||!Number.isSafeInteger(n)||
      n<(negative?-2147483648:0)||n>2147483647||(!negative&&Number(raw)<0))
    throw Error("크기와 여백은 0 이상의 pt 값으로, 좌표는 유효한 pt 값으로 입력하세요.");
  return n;
}

export function validateBox(box:Box,width:number,height:number) {
  if (!Object.hasOwn(alignments,box.align)) throw Error("세로 정렬을 선택하세요.");
  const {lIns,rIns,tIns,bIns}=box.inset;
  if (emu(lIns)+emu(rIns)>=width||emu(tIns)+emu(bIns)>=height)
    throw Error("여백의 합이 상자 너비와 높이보다 작아야 합니다.");
}

export function changed(a:Box,b:Box) {
  return a.align!==b.align||sides.some(k=>emu(a.inset[k])!==emu(b.inset[k]));
}

export function validatePoints(points:Point[],closed:boolean) {
  if (points.length<(closed?3:2)||points.length>128) throw Error("열린 경로는 2개, 닫힌 경로는 3개 이상, 최대 128개 점을 사용하세요.");
  for (const [i,p] of points.entries()) {
    if (![p.x,p.y].every(v=>Number.isInteger(v)&&v>=0&&v<=100)) throw Error("점 좌표는 0~100%의 정수로 입력하세요.");
    const next=points[(i+1)%points.length];
    if ((closed||i+1<points.length)&&p.x===next.x&&p.y===next.y) throw Error("이웃한 점을 서로 다른 곳에 배치하세요.");
  }
  const [a,b]=points;
  if (closed&&points.every(p=>(b.x-a.x)*(p.y-a.y)===(b.y-a.y)*(p.x-a.x)))
    throw Error("닫힌 경로의 점을 한 직선 밖으로 옮기세요.");
}

export function insertPoint(points:Point[],i:number) {
  const a=points[i],b=points[(i+1)%points.length];
  const p={x:Math.round((a.x+b.x)/2),y:Math.round((a.y+b.y)/2)};
  return [...points.slice(0,i+1),p,...points.slice(i+1)];
}

export function validate(d:Shape) {
  if (!Object.hasOwn(kinds,d.kind)) throw Error("도형을 선택하세요.");
  const w=emu(d.w),h=emu(d.h);
  emu(d.x,true);emu(d.y,true);
  if (!(w||h)||d.kind!=="line"&&(!w||!h)) throw Error("도형의 너비와 높이를 확인하세요.");
  if (d.kind==="freeform") validatePoints(d.points,d.closed);
  if (d.kind!=="line"&&d.label) {
    if (d.label.length>2000||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(d.label))
      throw Error("텍스트는 제어 문자 없이 2,000자까지 입력하세요.");
    validateBox(d.box,w,h);
  }
  return {w,h};
}
