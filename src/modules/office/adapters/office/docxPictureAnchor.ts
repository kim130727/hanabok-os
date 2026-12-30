// Coordinates are signed EMUs in wp:posOffset. Keep the source precision until the user edits an axis.
export const horizontal = {
  column: ["열", "docx.471"], page: ["페이지", "docx.472"],
  character: ["문자", "docx.473"], margin: ["여백", "docx.474"],
};
export const vertical = {
  paragraph: ["문단", "docx.475"], line: ["줄", "docx.476"], page: ["페이지", "docx.477"],
};
export type Axis = {base:string; pt:string};
export type Placement = {x:Axis; y:Axis; locked:boolean};

export function offset(pt:string) {
  const emu=Math.round(Number(pt)*12700);
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(pt) ||
      !Number.isSafeInteger(emu)||emu < -2147483648||emu > 2147483647)
    throw Error("위치는 약 −169093~169093pt 범위의 숫자로 입력하세요.");
  return emu||0;
}

export function policy({x,y}:Placement) {
  if (x.base==="page"&&y.base==="page") return "fixed";
  if (y.base==="line"||y.base==="paragraph") return "move";
  return "custom";
}

export function preset(d:Placement,mode:"move"|"fixed"):Placement {
  if (mode==="fixed") return {...d,x:{base:"page",pt:d.x.pt},y:{base:"page",pt:d.y.pt}};
  return {...d,y:{base:d.y.base==="line"?"line":"paragraph",pt:d.y.pt}};
}

function axisChanged(from:Axis,to:Axis,choices:typeof horizontal|typeof vertical) {
  // Empty base retains an existing alignment, percentage or unsupported relative reference verbatim.
  if (!from.base&&!to.base&&to.pt===from.pt) return false;
  if (!Object.hasOwn(choices,to.base)) throw Error("위치 기준을 선택하세요.");
  const value=offset(to.pt);
  return from.base!==to.base||value!==offset(from.pt);
}

export function changes(before:Placement,after:Placement) {
  const x=axisChanged(before.x,after.x,horizontal);
  const y=axisChanged(before.y,after.y,vertical);
  if (before.locked&&after.locked&&(x||y)) throw Error("위치를 변경하려면 앵커 잠금을 해제하세요.");
  return {x,y,locked:before.locked!==after.locked};
}
