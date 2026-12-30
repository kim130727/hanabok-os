export const actions={
  group:["그룹화","docx.512"],ungroup:["그룹 해제","docx.513"],
  forward:["앞으로 한 단계","docx.514"],backward:["뒤로 한 단계","docx.515"],
  front:["맨 앞으로","docx.516"],back:["맨 뒤로","docx.517"],
  left:["왼쪽 정렬","docx.518"],center:["가로 가운데","docx.518"],right:["오른쪽 정렬","docx.518"],
  top:["위쪽 정렬","docx.519"],middle:["세로 가운데","docx.519"],bottom:["아래쪽 정렬","docx.519"],
} as const;
export type Action=keyof typeof actions;
export type Order="front"|"back"|"forward"|"backward";
export type Align="left"|"center"|"right"|"top"|"middle"|"bottom";
export type Rect={x:number;y:number;w:number;h:number};

export function bounds(items:Rect[]) {
  if (!items.length) throw Error("도형을 선택하세요.");
  const x=Math.min(...items.map(r=>r.x)),y=Math.min(...items.map(r=>r.y));
  return {x,y,w:Math.max(...items.map(r=>r.x+r.w))-x,h:Math.max(...items.map(r=>r.y+r.h))-y};
}

export function align(r:Rect,b:Rect,action:Align) {
  const x=action==="left"?b.x:action==="center"?b.x+Math.round((b.w-r.w)/2):action==="right"?b.x+b.w-r.w:r.x;
  const y=action==="top"?b.y:action==="middle"?b.y+Math.round((b.h-r.h)/2):action==="bottom"?b.y+b.h-r.h:r.y;
  if ([x,y].some(n=>!Number.isSafeInteger(n)||n< -2147483648||n>2147483647))
    throw Error("정렬된 좌표가 DOCX 위치 범위를 벗어납니다.");
  return {x,y};
}

// Stack runs from back to front. A one-step move crosses one unselected neighbor per selected run.
export function reorder<T>(stack:T[],selection:Set<T>,action:Order) {
  const reverse=action==="back"||action==="backward";
  const list=stack.slice();
  if (reverse) list.reverse();
  if (action==="front"||action==="back") list.sort((a,b)=>Number(selection.has(a))-Number(selection.has(b)));
  else for (let i=list.length-2;i>=0;i--) {
    if (selection.has(list[i])&&!selection.has(list[i+1])) [list[i],list[i+1]]=[list[i+1],list[i]];
  }
  return reverse?list.reverse():list;
}

// Keep original height slots where possible, including documents with ties.
export function heights(values:number[],lower=-1,upper=4294967296) {
  if (upper-lower<=values.length) throw Error("잠긴 개체 사이에 쌓임 순서를 바꿀 공간이 없습니다.");
  let prev=lower;
  return values.map((v,i)=>{
    if (!Number.isSafeInteger(v)||v<0||v>=4294967296) throw Error("유효하지 않은 쌓임 순서입니다.");
    prev=Math.min(upper-values.length+i,Math.max(prev+1,v));
    return prev;
  });
}

export function project(group:Rect,childSpace:Rect,child:Rect) {
  if (!(childSpace.w>0&&childSpace.h>0&&group.w>0&&group.h>0))
    throw Error("그룹 좌표계의 크기를 확인하세요.");
  const x=(p:number)=>group.x+Math.round((p-childSpace.x)*group.w/childSpace.w);
  const y=(p:number)=>group.y+Math.round((p-childSpace.y)*group.h/childSpace.h);
  const out={x:x(child.x),y:y(child.y),w:x(child.x+child.w)-x(child.x),h:y(child.y+child.h)-y(child.y)};
  if (![out.x,out.y,out.w,out.h].every(Number.isSafeInteger)||Math.min(out.w,out.h)<0||
      [out.x,out.y].some(n=>n< -2147483648||n>2147483647)) throw Error("그룹 해제 후 좌표를 표현할 수 없습니다.");
  return out;
}
