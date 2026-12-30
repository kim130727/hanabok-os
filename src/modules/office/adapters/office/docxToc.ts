export type Mode="outline"|"tables"|"manual";
export const leaders={dot:"점선",hyphen:"파선",underscore:"밑줄",none:"없음"};
export type Leader=keyof typeof leaders;
export type Format={indent:number;size:number;bold:boolean};
export type Options={
  mode:Mode;title:string;depth:number;styles:{name:string;level:number}[];caption:string;
  leader:Leader;numbers:boolean;formats:Format[];
};
export type Row={level:number;label:string;page:string};
export type Input=Row & {style:string;sequences:string[]};
export type Draft=Options & {target:number;before:number;only:number;manual:string};
export function defaults():Options {
  return {mode:"outline",title:"목차",depth:3,styles:[],caption:"Table",leader:"dot",numbers:true,
    formats:Array.from({length:9},(_,i)=>({indent:i*12,size:11,bold:i===0}))};
}
const validLevel=(n:number)=>Number.isInteger(n)&&n>=1&&n<=9;
function checkText(label:string) {
  if (!label.trim()||/[\u0000-\u001f]/.test(label)) throw Error("빈 항목이나 제어 문자를 사용할 수 없습니다.");
}
export function instruction(d:Options) {
  if (d.title) checkText(d.title);
  if (!Object.hasOwn(leaders,d.leader)) throw Error("채움선을 선택하세요.");
  if (d.mode==="manual") return "";
  const hide=d.numbers?"":" \\n";
  if (d.mode==="tables") {
    if (!/^[\p{L}][\p{L}\p{N}_]{0,39}$/u.test(d.caption)) throw Error("표의 SEQ 이름을 확인하세요.");
    return 'TOC \\c "'+d.caption+'"'+hide;
  }
  if (!validLevel(d.depth)) throw Error("목차 수준은 1~9 사이로 선택하세요.");
  const names=new Set<string>();
  const mapped=d.styles.map(({name,level})=>{
    checkText(name);
    const key=name.toLowerCase();
    if (!validLevel(level)||names.has(key)||/[,;"\\]/.test(name))
      throw Error("중복되거나 사용할 수 없는 스타일 이름입니다.");
    names.add(key);
    return name+","+level;
  });
  return 'TOC \\o "1-'+d.depth+'" \\u'+(mapped.length?' \\t "'+mapped.join(",")+'"':"")+hide;
}

export function readInstruction(raw:string) {
  const d=defaults();
  const m=/^TOC\s+\\(?:o\s+"1-([1-9])"\s+\\u(?:\s+\\t\s+"([^"]+)")?|c\s+"([^"]+)")(\s+\\n)?$/i.exec(raw.trim());
  if (!m) throw Error("이 목차의 필드 옵션은 편집할 수 없습니다.");
  d.numbers=!m[4];
  if (m[3]) {d.mode="tables";d.caption=m[3];}
  else {
    d.depth=Number(m[1]);
    const parts=m[2]?.split(",")??[];
    for(let i=0;i<parts.length;i+=2) d.styles.push({name:parts[i],level:Number(parts[i+1])});
  }
  instruction(d);
  return d;
}

export function manualRows(value:string):Row[] {
  return value.split(/\r?\n/).filter(s=>s.trim()).map((line,i)=>{
    const parts=line.split("|").map(v=>v.trim());
    if (parts.length!==3||!validLevel(Number(parts[0]))||!parts[1]||parts[2].length>24)
      throw Error((i+1)+"번째 줄을 ‘수준 | 항목 | 쪽’ 형식으로 입력하세요.");
    return {level:Number(parts[0]),label:parts[1],page:parts[2]};
  });
}
export function generate(d:Draft,inputs:Input[],previous:Row[]) {
  const code=instruction(d);
  const levels=new Map(d.styles.map(m=>[m.name,m.level]));
  const fresh=d.mode==="manual"?manualRows(d.manual):inputs.flatMap(item=>{
    const level=d.mode==="tables"?
      (item.sequences.some(s=>s.toLowerCase()===d.caption.toLowerCase())?1:0):
      levels.get(item.style)??(item.level<=d.depth?item.level:0);
    if (!level||!item.label.trim()) return [];
    return [{level,label:item.label,page:item.page}];
  });
  // Do not associate a preserved row with a different level after structural changes.
  const retained=previous.map((row,index)=>({row,index})).filter(({row})=>row.level!==d.only);
  let cursor=0;
  if (d.only&&(!validLevel(d.only)||d.target<0||d.mode!=="outline")) throw Error("갱신할 기존 목차와 수준을 선택하세요.");
  const mismatch="다른 수준의 항목 구조가 바뀌었습니다. 전체 갱신을 선택하세요.";
  const rows=fresh.map(row=>{
    if (d.only&&row.level!==d.only) {
      const keep=retained[cursor++];
      if (keep?.row.level!==row.level) throw Error(mismatch);
      return {...keep.row,keep:keep.index};
    }
    checkText(row.label);
    const f=d.formats[row.level-1];
    if (!f||!Number.isInteger(f.indent)||f.indent<0||f.indent>180||!Number.isInteger(f.size)||f.size<6||f.size>36)
      throw Error("들여쓰기는 0~180pt, 글자 크기는 6~36pt의 정수로 입력하세요.");
    return {...row,page:d.numbers?row.page:"",keep:-1};
  });
  if (d.only&&cursor!==retained.length) throw Error(mismatch);
  if (!rows.length) throw Error(d.mode==="tables"?"선택한 SEQ 표 캡션이 없습니다.":"포함할 목차 항목이 없습니다.");
  return {code,rows};
}
