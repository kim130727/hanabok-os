export const kinds={footnote:"각주",endnote:"미주"};
export type Kind=keyof typeof kinds;
export const separators={separator:"구분선",continuationSeparator:"연속 구분선",continuationNotice:"이어짐 안내"};
export type Special=keyof typeof separators;
export type Line={mode:"keep"|"native"|"none"|"text";value:string};
export type Draft=Record<Special,Line>&{
  kind:Kind;start:string;ref:string;align:""|"superscript"|"baseline";
  mark:"keep"|"auto"|"custom";symbol:string;split:""|"allow"|"keep";position:""|"pageBottom"|"beneathText";
};
export function defaults(kind:Kind,ref=""):Draft {
  return {kind,ref,start:"",align:"",mark:"keep",symbol:"",split:"",position:"",
    separator:{mode:"keep",value:""},continuationSeparator:{mode:"keep",value:""},continuationNotice:{mode:"keep",value:""}};
}
export function keys(kind:Kind):Special[] {
  return kind==="footnote"?["separator","continuationSeparator","continuationNotice"]:["separator"];
}
export function nextId(ids:string[]) {
  const taken=new Set(ids.map(Number));
  if (taken.size!==ids.length||ids.some(s=>!/^[-]?\d+$/.test(s)||!Number.isSafeInteger(Number(s))))
    throw Error("주석 ID가 중복되었거나 올바르지 않습니다.");
  let id=1;
  while (taken.has(id)) id++;
  return String(id);
}
function valid(s:string,limit:number) {
  return s.trim()&&s.length<=limit&&!/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s);
}
export function validate(d:Draft) {
  if (d.start&&(!/^[1-9]\d{0,4}$/.test(d.start)||Number(d.start)>32767))
    throw Error("시작 번호는 1~32767 사이의 정수로 입력하세요.");
  for (const key of keys(d.kind)) {
    const {mode,value}=d[key];
    if (mode==="text"&&!valid(value,120)) throw Error(separators[key]+" 문구를 120자 이내로 입력하세요.");
    if (mode==="native"&&key==="continuationNotice") throw Error("이어짐 안내 문구를 입력하세요.");
  }
  if ((d.mark!=="keep"||d.align)&&!d.ref) throw Error("본문 참조를 선택하세요.");
  if (d.mark==="custom"&&(!valid(d.symbol,16)||Array.from(d.symbol).length>4||/\s/u.test(d.symbol)))
    throw Error("사용자 기호는 공백 없이 1~4자로 입력하세요.");
  if (d.kind==="endnote"&&(d.split||d.position||d.mark!=="keep")) throw Error("각주에만 적용할 수 있습니다.");
}
