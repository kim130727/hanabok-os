export const papers={A4:[11906,16838],A5:[8391,11906],A3:[16838,23811],Letter:[12240,15840],Legal:[12240,20160]};
export const formats={decimal:"1, 2, 3",upperRoman:"I, II, III",lowerRoman:"i, ii, iii",upperLetter:"A, B, C",lowerLetter:"a, b, c"};
export const separators={hyphen:"-",period:".",colon:":",emDash:"—",enDash:"–"};
export const edges={top:"위",bottom:"아래",left:"왼쪽",right:"오른쪽",gutter:"제본"};
export const lengths=["width","height","top","bottom","left","right","gutter","gap"] as const;
export type SectionValues=Record<typeof lengths[number],string> & {
  columns:string;format:string;start:string;chapter:string;separator:string;
};
export type SectionInfo={values:SectionValues;unequal:boolean;topBind:boolean;title:string};
export function paperName(d:SectionValues) {
  const w=Number(d.width)*20,h=Number(d.height)*20;
  return Object.entries(papers).find(([,size])=>size[0]===Math.min(w,h)&&size[1]===Math.max(w,h))?.[0]??"";
}

export function sectionLayout(info:SectionInfo,d:SectionValues) {
  const old=info.values;
  const changed=(key:keyof SectionValues)=>d[key]!==old[key];
  const measure=(key:typeof lengths[number])=>{
    const n=Number(d[key])*20;
    if (!d[key].trim() || !Number.isFinite(n) || Math.abs(n)>31680 ||
        Math.abs(n-Math.round(n))>1e-7 || (n<0 && (changed(key)||!["top","bottom"].includes(key))))
      throw Error("크기와 여백, 간격은 0~1584pt 범위에서 0.05pt 단위로 입력하세요.");
    return Math.round(n);
  };
  const width=measure("width"),height=measure("height");
  const left=measure("left"),right=measure("right"),top=measure("top"),bottom=measure("bottom");
  const gutter=measure("gutter"),gap=measure("gap");
  const bodyWidth=width-left-right-(info.topBind?0:gutter);
  const bodyHeight=height-Math.abs(top)-Math.abs(bottom)-(info.topBind?gutter:0);
  if (bodyWidth<=0 || bodyHeight<=0) throw Error("용지 크기와 여백을 조정해 본문 공간을 확보하세요.");
  const columns=Number(d.columns);
  if (!/^\d+$/.test(d.columns)||columns<1||columns>45) throw Error("단 수는 1~45 사이 정수로 입력하세요.");
  if (info.unequal && (changed("gap")||changed("columns"))) throw Error("폭이 다른 단의 개별 설정을 유지하세요.");
  if (!info.unequal && bodyWidth-gap*(columns-1)<columns) throw Error("단 간격이나 단 수를 줄이세요.");
  if (changed("format") && !Object.hasOwn(formats,d.format)) throw Error("쪽번호 형식을 확인하세요.");
  if (d.start!=="" && (!/^\d+$/.test(d.start)||Number(d.start)>32767))
    throw Error("시작 쪽번호를 0~32767 사이 정수로 입력하거나 비워 두세요.");
  if (d.chapter && (!/^[1-9]$/.test(d.chapter)||!Object.hasOwn(separators,d.separator)))
    throw Error("장 번호의 제목 수준과 구분 기호를 확인하세요.");
  return {width,height,left,right,top,bottom,gutter,gap,bodyWidth,bodyHeight,columns};
}

export function sectionOrder(count:number,index:number,target:number) {
  if (![index,target].every(n=>Number.isInteger(n)&&n>=0&&n<count)) throw Error("구역 위치를 확인하세요.");
  const order=Array.from({length:count},(_,i)=>i);
  order.splice(index,1);
  order.splice(target,0,index);
  return order;
}
