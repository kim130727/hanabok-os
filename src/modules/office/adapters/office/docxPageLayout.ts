export const alignNames={top:"위",center:"가운데",bottom:"아래",both:"분산"};
export const modes={normal:"일반",mirror:"맞쪽 여백",book:"책 접기",top:"상단 제본"};
export const sides=["top","bottom","left","right"] as const;
export const sideNames={top:"위",bottom:"아래",left:"왼쪽",right:"오른쪽"};
export type Margins=Record<typeof sides[number],number>;
export type PageInfo=Margins & {
  width:number;height:number;gutter:number;rightBind:boolean;
  grid:string;pitch:number;line:number;align:string;
};
export type PageDraft={
  mode:string;gutter:string;side:string;pitch:string;line:string;align:string;
  margins:Record<keyof Margins,string>;firstEnd:string;
};
export const emptyPage:PageDraft={mode:"",gutter:"",side:"",pitch:"",line:"",align:"",
  margins:{top:"",bottom:"",left:"",right:""},firstEnd:""};

export function twips(text:string,zero=false) {
  const n=Number(text)*20;
  if (!text.trim() || !Number.isFinite(n) || n<(zero?0:1) || n>31680 || Math.abs(n-Math.round(n))>1e-7)
    throw Error("여백과 줄 피치는 0.05pt 단위로 입력하세요. 줄 피치는 0보다 커야 합니다.");
  return Math.round(n);
}

export function characterDelta(text:string,normal:number) {
  const n=Number(text);
  if (!Number.isFinite(n) || n<0.05 || n>1584 || !(normal>0)) throw Error("문자 피치를 0.05~1584pt로 입력하세요.");
  return Math.round((n-normal)*4096);
}

export function pageLayout(page:PageInfo,draft:PageDraft,currentMode:string,normal:number) {
  const mode=draft.mode||currentMode;
  if (draft.mode && !Object.hasOwn(modes,draft.mode)) throw Error("제본 방식을 확인하세요.");
  if (draft.align && !Object.hasOwn(alignNames,draft.align)) throw Error("세로 맞춤을 확인하세요.");
  const next={...page};
  for (const k of sides) if (draft.margins[k]!=="") next[k]=twips(draft.margins[k],true);
  if (draft.gutter!=="") next.gutter=twips(draft.gutter,true);
  if (draft.line!=="") {
    next.line=twips(draft.line);
    if (!["linesAndChars","snapToChars"].includes(next.grid)) next.grid="lines";
  }
  if (draft.pitch!=="") {
    next.pitch=normal+characterDelta(draft.pitch,normal)/4096;
    next.grid="linesAndChars";
    if (!next.line) next.line=360;
  }
  if (draft.side) next.rightBind=draft.side==="right";
  if (draft.align) next.align=draft.align;
  const top=next.top+(mode==="top"?next.gutter:0);
  const left=next.left+(mode!=="top" && !next.rightBind?next.gutter:0);
  const width=next.width-next.left-next.right-(mode==="top"?0:next.gutter);
  const height=next.height-top-next.bottom;
  if (!(width>0 && height>0)) throw Error("여백과 제본 너비를 줄여 본문 영역을 확보하세요.");
  if ((draft.pitch && next.pitch*20>width) || (draft.line && next.line>height))
    throw Error("본문 영역보다 작은 격자 피치를 입력하세요.");
  return {next,left,top,width,height,mode};
}

export function hasPageEdits(d:PageDraft) {
  return !!(d.mode || d.gutter || d.side || d.pitch || d.line || d.align || sides.some(k=>d.margins[k]));
}
