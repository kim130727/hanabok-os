export const autoFields={
  DOCPROPERTY:["사용자 속성","docx.541"],IF:["조건","docx.542"],SEQ:["순번 재시작","docx.543"],
  STYLEREF:["제목 참조","docx.544"],LISTNUM:["목록 번호","docx.545"],NUMWORDS:["단어 수","docx.546"],
  NUMCHARS:["문자 수","docx.547"],QUOTE:["텍스트","docx.548"],HYPERLINK:["하이퍼링크","docx.549"],
  FORMULA:["표 계산","docx.550"],
} as const;
export type AutoKind=keyof typeof autoFields;
export const autoKinds=Object.keys(autoFields) as AutoKind[];
export const operators=["=","<>","<","<=",">",">="] as const;
export type Operator=typeof operators[number];
export type Code={kind:AutoKind;input:string;start:string;left:string;right:string;op:Operator;yes:string;no:string};
export function initial(kind:AutoKind,input=""):Code {
  return {kind,input,start:"1",left:"",right:"",op:"=",yes:"예",no:"아니요"};
}

export function quoted(s:string) {
  if (!s.trim()||s.length>255||/["\\\u0000-\u001f]/.test(s))
    throw Error("큰따옴표, 역슬래시와 줄 바꿈 없이 1~255자를 입력하세요.");
  return '"'+s+'"';
}

function compare(d:Code) {
  const {left,right,op}=d;
  if (!operators.includes(op)||/[*?]/.test(right)) throw Error("와일드카드 없이 비교 조건을 지정하세요.");
  const number=/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/;
  const numeric=number.test(left)&&number.test(right);
  if (numeric&&[left,right].some(v=>v.replace(/[-.]/g,"").length>15))
    throw Error("비교할 숫자는 15자리 이내로 입력하세요.");
  if (!numeric&&op!=="="&&op!=="<>") throw Error("크기 비교에는 두 개의 숫자를 입력하세요.");
  const a=numeric?Number(left):left.toLowerCase(),b=numeric?Number(right):right.toLowerCase();
  const ok={"=":a===b,"<>":a!==b,"<":a<b,"<=":a<=b,">":a>b,">=":a>=b}[op];
  const args=numeric?left+" "+op+" "+right:quoted(left)+" "+op+" "+quoted(right);
  return {instruction:"IF "+args+" "+quoted(d.yes)+" "+quoted(d.no),value:ok?d.yes:d.no};
}

export function literal(d:Code) {
  if (d.kind==="IF") return compare(d);
  if (d.kind==="QUOTE") return {instruction:"QUOTE "+quoted(d.input),value:d.input};
  if (!/^[1-9]\d{0,4}$/.test(d.start)||Number(d.start)>32767)
    throw Error("시작 번호는 1~32767 사이의 정수로 입력하세요.");
  if (d.kind==="LISTNUM") return {instruction:"LISTNUM NumberDefault \\l 1 \\s "+d.start,value:d.start+")"};
  if (d.kind!=="SEQ"||!/^[a-z][a-z0-9_]{0,39}$/i.test(d.input))
    throw Error("순번 이름은 영문자로 시작하는 40자 이내의 영문, 숫자, 밑줄로 입력하세요.");
  return {instruction:"SEQ "+d.input+" \\r "+d.start,value:d.start};
}

// Only recognize the instructions this editor can evaluate without running external code.
export function parseAuto(raw:string):Code|undefined {
  const code=raw.trim();
  if (/^(NUMWORDS|NUMCHARS)$/i.test(code)) return initial(code.toUpperCase() as AutoKind);
  let m=/^(DOCPROPERTY|STYLEREF|QUOTE|HYPERLINK)\s+"([^"\\]+)"$/i.exec(code);
  if (m) return initial(m[1].toUpperCase() as AutoKind,m[2]);
  m=/^SEQ\s+([A-Z][A-Z0-9_]*)\s+\\r\s+(\d+)$/i.exec(code);
  if (m) return {...initial("SEQ",m[1]),start:m[2]};
  m=/^LISTNUM\s+NumberDefault\s+\\l\s+1\s+\\s\s+(\d+)$/i.exec(code);
  if (m) return {...initial("LISTNUM"),start:m[1]};
  m=/^IF\s+("[^"\\]+"|-?\d+(?:\.\d+)?)\s+(=|<>|<=|>=|<|>)\s+("[^"\\]+"|-?\d+(?:\.\d+)?)\s+"([^"\\]+)"\s+"([^"\\]+)"$/i.exec(code);
  if (m) return {...initial("IF"),left:m[1].replaceAll('"',""),right:m[3].replaceAll('"',""),
    op:m[2] as Operator,yes:m[4],no:m[5]};
}

export function headingText(rows:{at:number;name:string;value:string}[],at:number,name:string) {
  const matches=rows.filter(r=>r.name===name&&r.value.trim());
  if (matches.some(r=>r.at===at)) throw Error("참조할 제목과 다른 문단을 선택하세요.");
  const row=matches.filter(r=>r.at<at).at(-1)??matches[0];
  if (!row) throw Error("지정한 제목 스타일의 문단이 없습니다.");
  return row.value;
}
