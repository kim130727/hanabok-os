export const modes={point:"삽입점",range:"문자 범위",multi:"여러 문단",cell:"표 셀"};
export type Mode=keyof typeof modes;
export type Draft={mode:Mode;first:number;last:number;start:number;end:number;cell:number;author:string;message:string};
export type Anchor={id:string;start:number;end:number};
export type CommentItem={id:string;author:string;date:string;message:string;location:string;quote:string;
  parent:string;anchor?:Anchor;deletable:boolean};
const segmenter=new Intl.Segmenter("ko",{granularity:"grapheme"});
export function boundaries(value:string) {
  return [...Array.from(segmenter.segment(value),s=>s.index),value.length];
}
export function offsets(start:string,end:string,d:Draft) {
  const left=boundaries(start),right=d.mode==="multi"?boundaries(end):left;
  const a=left[d.start],b=d.mode==="point"?a:right[d.end];
  if (a===undefined||b===undefined) throw Error("문단 안의 글자 위치를 입력하세요.");
  if (d.mode==="range"&&a>=b) throw Error("끝 위치는 시작 위치보다 커야 합니다.");
  if (d.mode==="multi"&&d.last<=d.first) throw Error("시작 문단 뒤의 끝 문단을 선택하세요.");
  return [a,b];
}
export function message(s:string) {
  const clean=s.trim().replace(/\r\n?/g,"\n");
  if (!clean||clean.length>4000||/[\u0000-\u0009\u000b-\u001f\p{Cs}\uFFFE\uFFFF]/u.test(clean))
    throw Error("댓글을 제어 문자 없이 1~4000자로 입력하세요.");
  return clean;
}
export function overlaps(a:Anchor,b:Anchor) {
  if (a.start===a.end||b.start===b.end) return a.start<=b.end&&b.start<=a.end;
  return a.start<b.end&&b.start<a.end;
}
export function selectedComments(items:CommentItem[],scope:"all"|"selected"|"none",ids:Set<string>) {
  return items.filter(item=>scope==="all"||scope==="selected"&&ids.has(item.id));
}
