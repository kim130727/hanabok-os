export type Draft={
  target:number;kind:"text"|"repeat";at:number;tag:string;alias:string;values:string[];
  placeholder:string;initial:string;required:boolean;limit:string;readOnly:boolean;allowDelete:boolean;
};
export const empty=(at=0):Draft=>({target:-1,kind:"text",at,tag:"",alias:"",values:[""],
  placeholder:"",initial:"",required:false,limit:"",readOnly:false,allowDelete:true});
export function lockValue(d:Pick<Draft,"readOnly"|"allowDelete">) {
  return d.readOnly?(d.allowDelete?"contentLocked":"sdtContentLocked"):(d.allowDelete?"unlocked":"sdtLocked");
}
export function readLock(lock:string) {
  if (!["","unlocked","contentLocked","sdtLocked","sdtContentLocked"].includes(lock))
    throw Error("지원하지 않는 잠금 설정입니다.");
  return {readOnly:lock==="contentLocked"||lock==="sdtContentLocked",allowDelete:!lock||lock==="unlocked"||lock==="contentLocked"};
}
export function duplicates(tags:string[],d:Draft) {
  const key=d.tag.trim().normalize();
  return key?tags.filter((s,i)=>i!==d.target&&s.trim().normalize()===key).length:0;
}
const segmenter=new Intl.Segmenter("ko",{granularity:"grapheme"});
export function lengthOf(s:string) {
  let n=0;
  for (const _ of segmenter.segment(s)) n++;
  return n;
}
export function check(d:Draft,previous?:Draft) {
  if (previous?.readOnly&&JSON.stringify(d.values)!==JSON.stringify(previous.values))
    throw Error("읽기 전용입니다. 잠금을 해제한 사본을 다시 열어 입력하세요.");
  if (previous&&!previous.allowDelete&&d.values.length<previous.values.length)
    throw Error("삭제가 잠긴 항목입니다.");
  if (d.target<0&&!d.tag.trim()) throw Error("새 컨트롤의 태그를 입력하세요.");
  if (d.limit&&(!/^[1-9]\d{0,4}$/.test(d.limit)||Number(d.limit)>32767))
    throw Error("글자 수 제한은 1~32767 사이의 정수로 입력하세요.");
  if (!d.values.length||d.kind==="text"&&d.values.length!==1)
    throw Error("컨트롤의 항목 수를 확인하세요.");
  for (const s of [d.tag,d.alias,d.placeholder,d.initial,...d.values]) {
    if (/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)) throw Error("줄 바꿈과 제어 문자는 사용할 수 없습니다.");
  }
  if (d.required&&d.values.some(v=>!v.trim())) throw Error("필수 입력 항목을 모두 채우세요.");
  if (d.limit&&[d.initial,...d.values].some(v=>lengthOf(v)>Number(d.limit)))
    throw Error("입력값과 기본값은 각각 "+d.limit+"자 이내로 입력하세요.");
}
export function freeId(taken:string[]) {
  const used=new Set(taken.map(Number));
  let id=1;
  return ()=>{while (used.has(id)) id++;return String(id++);};
}
