export const encodings=["utf-8","utf-16le","utf-16be","euc-kr"] as const;
export type Encoding=typeof encodings[number];
export type Paragraph={kind:"paragraph";value:string;level:number};
export type Table={kind:"table";rows:string[][];headers:number};
export type Block=Paragraph|Table;

export function decodeText(bytes:Uint8Array,encoding:Encoding) {
  if (!bytes.length||bytes.length>1024*1024) throw Error("텍스트 파일은 1바이트 이상 1MB 이하로 선택하세요.");
  const [a,b,c]=bytes;
  const bom=a===255&&b===254?"utf-16le":a===254&&b===255?"utf-16be":
    a===239&&b===187&&c===191?"utf-8":undefined;
  if (bom&&bom!==encoding) throw Error("파일 표시와 일치하는 "+bom.toUpperCase()+" 인코딩을 선택하세요.");
  let value:string;
  try {value=new TextDecoder(encoding,{fatal:true}).decode(bytes);}
  catch {throw Error("문자를 해석할 수 없습니다. 인코딩을 확인하세요.");}
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(value))
    throw Error("텍스트 형식이나 인코딩을 확인하세요.");
  return value.replace(/\r\n?/g,"\n");
}

// A deliberately small RTF subset. Unknown destinations must never become body text.
export function simpleRtf(raw:string) {
  if (!raw.startsWith("{\\rtf1")||/[^\x09\x0a\x20-\x7e]/.test(raw)) throw Error("기본 RTF 1 문서만 지원합니다.");
  const rejected=()=>Error("지원하지 않는 RTF 구조입니다. 원본에서 TXT로 저장한 뒤 가져오세요.");
  let depth=0,out="";
  const token=/\\([a-z]+)(-?\d+)? ?|\\([\\{}])|([{}])|([^\\{}]+)/y;
  for (let i=0;i<raw.length;) {
    token.lastIndex=i;
    const m=token.exec(raw);
    if (!m) throw rejected();
    i=token.lastIndex;
    const [,key,arg,escaped,brace,plain]=m;
    if (brace==="{") {
      if (++depth>32) throw rejected();
    } else if (brace==="}") {
      if (--depth<0||depth===0&&raw.slice(i).trim()) throw rejected();
      if (!depth) break;
    } else if (escaped) out+=escaped;
    else if (plain) out+=plain.replaceAll("\n","");
    else if (key==="par"||key==="line") out+="\n";
    else if (key==="tab") out+="\t";
    else if (key==="u") {
      const n=Number(arg);
      if (!Number.isInteger(n)||n< -32768||n>32767||raw[i++]!=="?") throw rejected();
      out+=String.fromCharCode(n&65535);
    } else if (key==="rtf"?arg!=="1"||m.index!==1:key==="uc"?arg!=="1":
      !["ansi","deff","pard","plain","b","i","ul","ulnone","fs","f","ql","qr","qc","lang"].includes(key)) throw rejected();
  }
  if (depth||/[\p{Cs}\u0000-\u0008\u000b-\u001f\ufffe\uffff]/u.test(out)) throw rejected();
  return out;
}

export function paragraph(value:string,level=0):Paragraph {return {kind:"paragraph",value,level};}
export function outline(blocks:Block[]) {
  let previous=0;
  const issues:{at:number;note:string}[]=[];
  blocks.forEach((block,at)=>{
    if (block.kind==="table") {
      if (!block.headers) issues.push({at,note:"첫 행에 표 머리글 표시가 없습니다."});
      else if (block.rows.slice(0,block.headers).some(row=>!row.length||row.some(cell=>!cell.trim())))
        issues.push({at,note:"표 머리글에 빈 셀이 있습니다."});
    } else if (block.level) {
      if (block.level>previous+1) issues.push({at,note:"제목 수준을 건너뛰었습니다. "+(previous?"H"+previous:"시작")+" → H"+block.level});
      if (!block.value.trim()) issues.push({at,note:"제목 내용이 비어 있습니다."});
      previous=block.level;
    }
  });
  return issues;
}

export function label(block:Block) {
  return block.kind==="table"?"표 "+block.rows.length+"행":block.level?"제목 "+block.level:"본문";
}
export function content(block:Block) {
  return block.kind==="table"?block.rows.map(r=>r.join(" | ")).join("\n"):block.value;
}
const escape=(s:string)=>s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
const inline=(s:string)=>escape(s).replaceAll("\n","<br>");
export function htmlDocument(blocks:Block[],title:string) {
  const body=blocks.map(b=>{
    if (b.kind==="paragraph") {
      if (b.level>6) return '<p role="heading" aria-level="'+b.level+'">'+inline(b.value)+'</p>';
      const tag=b.level?"h"+b.level:"p";
      return "<"+tag+">"+inline(b.value)+"</"+tag+">";
    }
    const row=(cells:string[],header:boolean)=>"<tr>"+cells.map(c=>header?
      '<th scope="col">'+inline(c)+'</th>':"<td>"+inline(c)+"</td>").join("")+"</tr>";
    const head=b.headers?"<thead>"+b.rows.slice(0,b.headers).map(c=>row(c,true)).join("")+"</thead>":"";
    return "<table>"+head+"<tbody>"+b.rows.slice(b.headers).map(c=>row(c,false)).join("")+"</tbody></table>";
  }).join("\n");
  return '<!doctype html>\n<html lang="ko"><head><meta charset="utf-8"><title>'+escape(title)+
    '</title></head><body><main>\n'+body+'\n</main></body></html>';
}
