export type Recipient={row:number;values:string[]};
export type List={headers:string[];records:Recipient[]};
export type Rule={kind:"value"|"if";name:string;picture?:string;op?:string;match?:string;yes?:string;no?:string}|{kind:"next"};
export type Options={blank:string;formats:Map<string,string>};
export const key=(s:string)=>s.trim().normalize().toLowerCase();
export const pictures=["0","#,##0","#,##0.00","0.00","yyyy-MM-dd","yyyy.MM.dd","yyyy년 M월 d일","MM/dd/yyyy"];
export function recipients(rows:string[][]):List {
  const headers=(rows[0]??[]).map(s=>s.trim());
  if (headers.some(h=>h.length>255)) throw Error("열 이름은 255자 이내로 입력하세요.");
  if (!headers.length||headers.length>128||headers.some(s=>!s)||new Set(headers.map(key)).size!==headers.length)
    throw Error("첫 행에 서로 다른 열 이름을 1~128개 입력하세요.");
  if (rows.some(row=>row.some(v=>/[\x00-\x08\x0b\x0c\x0e-\x1f\uFFFE\uFFFF]/.test(v)))) throw Error("데이터에 사용할 수 없는 제어 문자가 있습니다.");
  const records:Recipient[]=[];
  for (let i=1;i<rows.length;i++) {
    const values=rows[i];
    if (values.every(v=>!v.trim())) continue;
    if (values.length>headers.length) throw Error((i+1)+"행에 제목이 없는 열이 있습니다.");
    records.push({row:i+1,values:headers.map((_,j)=>values[j]??"")});
  }
  if (!records.length||records.length>5000) throw Error("데이터 행은 1~5,000개까지 지원합니다.");
  return {headers,records};
}
export function groups(records:Recipient[],excluded:Set<number>,width:number) {
  const filtered=records.filter(r=>!excluded.has(r.row));
  const result:Recipient[][]=[];
  for (let i=0;i<filtered.length;i+=width) result.push(filtered.slice(i,i+width));
  return result;
}

const invalid="지원하지 않는 병합 필드 형식입니다.";
export function rule(code:string):Rule|undefined {
  const src=code.trim().replace(/\s+\\\*\s+MERGEFORMAT$/i,"");
  if (!/^(?:MERGEFIELD|NEXT|IF|NEXTIF|SKIPIF|MERGEREC|MERGESEQ)\b/i.test(src)) return;
  if (/^NEXT$/i.test(src)) return {kind:"next"};
  const field=/^MERGEFIELD\s+(?:"([^"]+)"|([^\s"\\]+))(?:\s+\\([#@])\s*(?:"([^"]+)"|(\S+)))?$/i.exec(src);
  if (field) {
    const picture=field[4]??field[5];
    if (picture&&((field[3]==="@")!==/[yMd]/.test(picture))) throw Error(invalid);
    return {kind:"value",name:field[1]??field[2],picture};
  }
  const test=/^IF\s+(?:"([^"]+)"|([^\s"=<>]+))\s*(<>|<=|>=|=|<|>)\s*(?:"([^"]*)"|([^\s"]+))\s+"([^"]*)"\s+"([^"]*)"$/i.exec(src);
  if (test) return {kind:"if",name:test[1]??test[2],op:test[3],match:test[4]??test[5],yes:test[6],no:test[7]};
  throw Error(invalid);
}
export function marker(s:string):Rule {
  const token=s.trim();
  if (!token||token.includes('"')&&!/^(IF|MERGEFIELD)\s/i.test(token)) throw Error(invalid);
  return rule(token)??{kind:"value",name:token};
}
function numeric(s:string) {
  const v=s.trim();
  return /^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(v)?Number(v.replaceAll(",","")):NaN;
}
function compare(value:string,op:string,target:string) {
  const a=numeric(value),b=numeric(target);
  const cmp=op==="="||op==="<>"?Number(key(value)!==key(target)):
    Number.isFinite(a)&&Number.isFinite(b)?a-b:value.localeCompare(target,"ko");
  return op==="="?cmp===0:op==="<>"?cmp!==0:op===">"?cmp>0:op==="<"?cmp<0:op===">="?cmp>=0:cmp<=0;
}
export function formatValue(value:string,picture:string) {
  if (!picture) return value;
  const number=/^(#,##)?0(?:\.(0{1,6}))?$/.exec(picture);
  if (number) {
    const v=numeric(value),digits=number[2]?.length??0;
    if (!Number.isFinite(v)||Math.abs(v)>Number.MAX_SAFE_INTEGER) throw Error("숫자를 확인하세요.");
    return v.toLocaleString("ko-KR",{useGrouping:!!number[1],minimumFractionDigits:digits,maximumFractionDigits:digits});
  }
  if (!pictures.includes(picture)&&!["yyyy/MM/dd","yyyy-M-d","M/d/yyyy"].includes(picture))
    throw Error("지원하지 않는 표시 형식입니다.");
  const date=/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/.exec(value.trim());
  if (!date) throw Error("연-월-일 날짜를 확인하세요.");
  const [,y,m,d]=date,day=new Date(Date.UTC(+y,+m-1,+d));
  if (day.getUTCFullYear()!==+y||day.getUTCMonth()!==+m-1||day.getUTCDate()!==+d) throw Error("날짜를 확인하세요.");
  return picture.replace(/yyyy|MM?|dd?/g,t=>t==="yyyy"?y:String(Number(t[0]==="M"?m:d)).padStart(t.length,"0"));
}
export function render(rules:Rule[],headers:string[],batch:Recipient[],options:Options) {
  const columns=new Map(headers.map((h,i)=>[key(h),i]));
  let cursor=0;
  return rules.map(r=>{
    if (r.kind==="next") {cursor++;return "";}
    const i=columns.get(key(r.name));
    if (i===undefined) throw Error("데이터에 ‘"+r.name+"’ 열이 없습니다.");
    const record=batch[cursor];
    if (!record) return "";
    const raw=record.values[i];
    if (r.kind==="if") return compare(raw,r.op!,r.match!)?r.yes!:r.no!;
    if (!raw.trim()) return options.blank;
    try {return formatValue(raw,options.formats.get(headers[i])??r.picture??"");}
    catch(error) {throw Error(record.row+"행 "+headers[i]+" · "+(error as Error).message);}
  });
}
