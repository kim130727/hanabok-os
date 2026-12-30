export const actions={
  mail:["이메일 링크","docx.521"],file:["파일 링크 안전 확인","docx.522"],heading:["제목 링크","docx.523"],
  rename:["북마크 이름 변경","docx.524"],remove:["북마크 삭제","docx.525"],range:["북마크 범위 추가","docx.526"],
  REF:["REF 텍스트","docx.527"],PAGEREF:["PAGEREF 쪽번호","docx.528"],NOTEREF:["NOTEREF 각주","docx.529"],
  broken:["끊어진 참조 확인","docx.530"],
} as const;
export type Action=keyof typeof actions;
export type Request={action:Action;at:number;end:number;target:string;value:string;label:string};
export const fold=(s:string)=>s.toLowerCase();

export function emailTarget(address:string) {
  const [local,domain,...rest]=address.split("@");
  if (!local||local.length>64||address.length>254||!domain||rest.length||local.includes("..")||
      /^[.]|[.]$/.test(local)||!/^[a-z0-9._+-]+$/i.test(local)||!domain.includes(".")||
      !domain.split(".").every(p=>/^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/i.test(p)))
    throw Error("이메일 주소 한 개를 입력하세요.");
  return "mailto:"+address;
}

export function checkFile(value:string) {
  if (!value.trim()) return "검사할 링크를 입력하세요.";
  if (/^(?:file:|[a-z]:|[\\/]{1,2}|\.{1,2}[\\/])/i.test(value.trim()))
    return "차단 · 로컬 파일과 네트워크 경로는 열거나 삽입할 수 없습니다.";
  return "차단 · 파일 링크를 열거나 삽입할 수 없습니다. 이메일이나 문서 내 제목을 사용하세요.";
}

export function checkName(name:string,names:string[]) {
  if (!/^\p{L}[\p{L}\p{N}_]{0,39}$/u.test(name)) throw Error("문자로 시작하는 40자 이내의 문자, 숫자, 밑줄을 사용하세요.");
  if (names.some(n=>fold(n)===fold(name))) throw Error("이미 사용 중인 북마크 이름입니다.");
}

export function checkRange(start:number,end:number,ranges:{start:number;end:number}[]) {
  if (end<start) throw Error("마지막 문단을 시작 문단 이후로 지정하세요.");
  if (ranges.some(r=>r.start<start&&start<r.end&&r.end<end||start<r.start&&r.start<end&&end<r.end))
    throw Error("기존 북마크와 일부만 겹칩니다. 범위를 완전히 포함하거나 분리하세요.");
}

// Match just the target token. Preserve quotes, field switches and casing around it.
export function fieldTarget(code:string) {
  const match=/^(\s*(REF|PAGEREF|NOTEREF|HYPERLINK\s+\\l)\s+)("([^"]+)"|[^\s"\\]+)(?=\s|$)/i.exec(code);
  if (!match) return;
  const name=match[4]??match[3];
  const start=match[1].length+(match[4]?1:0);
  const kind=match[2].toUpperCase().split(/\s/)[0];
  return {name,kind,replace:(next:string)=>code.slice(0,start)+next+code.slice(start+name.length)};
}

export function replaceRuns(runs:string[],before:string,after:string) {
  if (runs.join("")!==before) throw Error("필드 코드가 변경되었습니다.");
  let start=0;
  return runs.map((run,i)=>{
    const next=after.slice(start,i===runs.length-1?undefined:start+run.length);
    start+=run.length;
    return next;
  });
}
