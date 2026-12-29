export type TabStop={pos:number;align:string;leader:string;original?:number};
export const alignments:Record<string,string>={
  left:"왼쪽",center:"가운데",right:"오른쪽",decimal:"소수점",bar:"막대",start:"시작",end:"끝",num:"목록",clear:"상속 해제",
};
export const leaders:Record<string,string>={
  none:"없음",dot:"점 ·····",hyphen:"파선 -----",underscore:"밑줄 _____",heavy:"굵은 선",middleDot:"가운뎃점",
};

export function tabUnits(text:string,interval=false) {
  const raw=Number(text)*20;
  if (!text.trim() || !Number.isFinite(raw) || raw<(interval?1:-31680) || raw>31680 || Math.abs(raw-Math.round(raw))>1e-7)
    throw Error(interval?"기본 간격은 0.05~1584pt에서 0.05pt 단위로 입력하세요.":"위치는 -1584~1584pt에서 0.05pt 단위로 입력하세요.");
  return Math.round(raw);
}

export function effectiveTabs(...layers:TabStop[][]) {
  const active=new Map<number,TabStop>();
  for (const layer of layers) for (const tab of layer) {
    if (tab.align==="clear") active.delete(tab.pos);
    else active.set(tab.pos,tab);
  }
  return [...active.values()].sort((a,b)=>a.pos-b.pos);
}

export function updateTab(direct:TabStop[],old:number|undefined,next?:TabStop) {
  const previous=direct.find(t=>t.pos===old);
  if (old!==undefined && !previous) throw Error("수정할 탭을 다시 선택하세요.");
  if (previous?.align==="num") throw Error("목록 탭은 고급 목록 번호에서 변경하세요.");
  const rest=direct.filter(t=>t.pos!==old);
  if (!next) return rest;
  if (rest.some(t=>t.pos===next.pos)) throw Error("이 위치에 이미 탭이 있습니다.");
  if (!Number.isSafeInteger(next.pos) || !Object.hasOwn(alignments,next.align) ||
      next.align==="num" || !Object.hasOwn(leaders,next.leader)) throw Error("탭 위치와 정렬을 확인하세요.");
  const leader=next.align==="bar"||next.align==="clear"?"none":next.leader;
  return [...rest,{...next,leader,original:previous?.original}].sort((a,b)=>a.pos-b.pos);
}

export function decimalSymbol(locale:string) {
  if (!["ko-KR","en-US","de-DE","fr-FR","ar-EG"].includes(locale)) throw Error("소수점 기준을 선택하세요.");
  const decimal=new Intl.NumberFormat(locale).formatToParts(1.5).find(p=>p.type==="decimal");
  if (!decimal) throw Error("소수 구분자를 확인할 수 없습니다.");
  return decimal.value;
}
