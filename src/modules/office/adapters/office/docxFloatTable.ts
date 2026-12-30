export const sides={left:"왼쪽",right:"오른쪽",top:"위",bottom:"아래"};
export const origins={margin:"여백",page:"페이지",text:"본문"};
export const horizontal={absolute:"직접 지정",left:"왼쪽",center:"가운데",right:"오른쪽",inside:"안쪽",outside:"바깥쪽"};
export const vertical={absolute:"직접 지정",top:"위",center:"가운데",bottom:"아래",inside:"안쪽",outside:"바깥쪽"};
export type Placement={
  floating:boolean;anchor:string;avoid:boolean;horizontal:string;vertical:string;
  x:string;y:string;xAlign:string;yAlign:string;
  gap:Record<keyof typeof sides,string>;
};
export type PageBox={width:number;height:number;left:number;top:number;right:number;bottom:number;
  tableWidth:number;tableHeight:number};
export const defaultPlacement:Placement={floating:false,anchor:"",avoid:true,horizontal:"margin",vertical:"text",
  x:"0",y:"0",xAlign:"absolute",yAlign:"absolute",gap:{left:"9",right:"9",top:"0",bottom:"0"}};

export function placementChanged(old:Placement,d:Placement) {
  if (old.floating!==d.floating) return true;
  if (!d.floating) return false;
  return old.horizontal!==d.horizontal||old.vertical!==d.vertical||old.anchor!==d.anchor||old.avoid!==d.avoid||
    old.xAlign!==d.xAlign||old.yAlign!==d.yAlign||
    (d.xAlign==="absolute"&&old.x!==d.x)||(d.yAlign==="absolute"&&old.y!==d.y)||
    Object.keys(sides).some(k=>old.gap[k as keyof typeof sides]!==d.gap[k as keyof typeof sides]);
}

// Word stores the absolute position with a one-twip bias. Distances from
// surrounding text use ordinary twips (MS-OI29500 2.1.162).
export function toUnits(value:string,position=false) {
  const n=Number(value)*20;
  const bias=position?1:0;
  if (!value.trim()||!Number.isFinite(n)||n<0||n>32767-bias+1e-7||Math.abs(n-Math.round(n))>1e-7)
    throw Error(position?"위치는 0~1638.3pt에서 0.05pt 단위로 입력하세요.":"본문 간격은 0~1638.35pt에서 0.05pt 단위로 입력하세요.");
  return Math.round(n)+bias;
}
export function readPosition(raw:string) {
  return String(Math.max(0,Number(raw||0)-1)/20);
}

function offset(align:string,space:number,absolute:string) {
  if (align==="absolute") return toUnits(absolute,true)-1;
  if (align==="center") return space/2;
  return ["right","bottom","outside"].includes(align)?space:0;
}

export function placementPreview(box:PageBox,d:Placement) {
  if (![box.width,box.height,box.tableWidth,box.tableHeight].every(n=>Number.isFinite(n)&&n>0)||
      !(box.width>box.left+box.right&&box.height>box.top+box.bottom))
    throw Error("용지 크기와 표 너비를 확인하세요.");
  if (!d.floating) return null;
  if (!Object.hasOwn(origins,d.horizontal)||!Object.hasOwn(origins,d.vertical)||
      !Object.hasOwn(horizontal,d.xAlign)||!Object.hasOwn(vertical,d.yAlign)||
      (d.vertical==="text"&&d.yAlign!=="absolute")) throw Error("표의 기준과 정렬을 확인하세요.");
  const bodyWidth=box.width-box.left-box.right;
  const bodyHeight=box.height-box.top-box.bottom;
  const hx=d.horizontal==="page",vy=d.vertical==="page";
  const x=(hx?0:box.left)+offset(d.xAlign,(hx?box.width:bodyWidth)-box.tableWidth,d.x);
  // The anchor paragraph's page is resolved by the word processor.
  const y=(vy?0:box.top)+offset(d.yAlign,(vy?box.height:bodyHeight)-box.tableHeight,d.y);
  if (x>=box.width||x+box.tableWidth<=0||y>=box.height||y+box.tableHeight<=0)
    throw Error("표가 용지 밖에 놓입니다. 위치나 기준을 변경하세요.");
  const left=x-toUnits(d.gap.left),right=x+box.tableWidth+toUnits(d.gap.right);
  const top=y-toUnits(d.gap.top),bottom=y+box.tableHeight+toUnits(d.gap.bottom);
  const flowLeft=Math.max(0,Math.min(bodyWidth,left-box.left));
  const flowRight=Math.max(0,Math.min(bodyWidth,box.width-box.right-right));
  return {x,y,left,right,top,bottom,flowLeft,flowRight,
    clipped:x<0||x+box.tableWidth>box.width||y<0||y+box.tableHeight>box.height};
}
