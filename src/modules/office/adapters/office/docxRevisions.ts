export const actions={
  rowIn:["표 행 삽입","docx.583"],rowOut:["표 행 삭제","docx.584"],merge:["셀 세로 병합","docx.585"],
  split:["문단 나누기","docx.586"],join:["문단 병합","docx.587"],style:["문단 스타일 변경","docx.588"]
} as const;
export type Action=keyof typeof actions;
export type Request={action:Action;author:string;at:number;offset:number;style:string;column:number};
export type Change={author:string;date:string;id:string;label:string;before:string;after:string;location:string;page:number};
export function authorName(value:string) {
  if (!value.trim()||value.length>80||/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(value))
    throw Error("작성자 이름을 80자 이내로 입력하세요.");
  return value.trim();
}
export function newIds(existing:string[],pair=false) {
  const used=new Set(existing.map(Number));
  let id=1;
  return ()=>{
    while (used.has(id)||pair&&used.has(id+1)) id++;
    pair=false;
    return String(id++);
  };
}
export function visible(list:Change[],author:string|null) {
  return list.flatMap((c,i)=>author===null||author===c.author?[i]:[]);
}
export function step(ids:number[],current:number,delta:1|-1) {
  const at=ids.indexOf(current);
  if (!ids.length) return -1;
  if (at<0) return delta===1?ids[0]:ids[ids.length-1];
  return ids[(at+delta+ids.length)%ids.length];
}
export function splitOffset(value:string,index:number) {
  const units=Array.from(new Intl.Segmenter("ko",{granularity:"grapheme"}).segment(value));
  if (!Number.isInteger(index)||index<1||index>=units.length) throw Error("첫 글자와 마지막 글자 사이에서 나눌 위치를 지정하세요.");
  return units[index].index;
}
export function mergeState(value:string) {
  if (value==="cont") return "continue";
  if (value==="rest") return "restart";
  if (value==="") return "";
  throw Error("셀 병합 변경 정보를 확인하세요.");
}
