export const fields={
  DOCPROPERTY:["문서 속성","docx.531"],FILENAME:["파일 이름","docx.532"],
  AUTHOR:["작성자","docx.533"],TITLE:["제목","docx.534"],SUBJECT:["주제","docx.535"],
  SAVEDATE:["마지막 저장일","docx.536"],CREATEDATE:["만든 날짜","docx.537"],PRINTDATE:["마지막 인쇄일","docx.538"],
  SECTION:["현재 구역 번호","docx.539"],SECTIONPAGES:["구역 쪽 수","docx.540"],
} as const;
export type Kind=keyof typeof fields;
export const kinds=Object.keys(fields) as Kind[];
export type InfoCode={kind:Kind;property:string;path:boolean};
export type Property={name:string;value:string;label:string};
export type Section={section:number;pages:number|undefined};
export type Values={properties:Property[];filename:string;author:string;title:string;subject:string;
  SAVEDATE:string;CREATEDATE:string;PRINTDATE:string};
const dates=["SAVEDATE","CREATEDATE","PRINTDATE"];
const format=String.raw`\@ "yyyy-MM-dd"`;

export function codeOf({kind,property,path}:InfoCode) {
  if (kind==="DOCPROPERTY") {
    if (!property.trim()||/["\\\u0000-\u001f]/.test(property)||property.length>255)
      throw Error("사용할 수 없는 문서 속성 이름입니다.");
    return 'DOCPROPERTY "' + property + '"';
  }
  if (kind==="FILENAME"&&path) return "FILENAME \\p";
  return dates.includes(kind)?kind+" "+format:kind;
}

// Refresh only fields whose entire instruction is understood. In particular, AUTHOR may have a setter argument.
export function parseCode(code:string):InfoCode|undefined {
  const match=/^([A-Z]+)(?:\s+(.+))?$/is.exec(code.trim());
  const kind=match?.[1].toUpperCase() as Kind;
  if (!kinds.includes(kind)) return;
  const arg=match?.[2]??"";
  if (kind==="DOCPROPERTY") {
    const value=/^(?:"([^"\\]+)"|([^\s"\\]+))$/.exec(arg);
    if (value) return {kind,property:value[1]??value[2],path:false};
    return;
  }
  if (dates.includes(kind)?arg!==format:arg&&!(kind==="FILENAME"&&/^\\p$/i.test(arg))) return;
  return {kind,property:"",path:kind==="FILENAME"&&!!arg};
}

export function documentName(title:string) {
  const leaf=title.split(/[\\/]/).pop()?.trim()??"";
  if (!leaf||/[\u0000-\u001f]/.test(leaf)) throw Error("문서 이름을 확인하세요.");
  return /\.docx$/i.test(leaf)?leaf:leaf+".docx";
}

export function metadataDate(raw:string) {
  if (!raw) return "";
  const match=/^(\d{4}-\d{2}-\d{2})(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)?)?$/.exec(raw);
  if (!match||!Number.isFinite(Date.parse(raw))||new Date(match[1]).toISOString().slice(0,10)!==match[1])
    throw Error("문서에 기록된 날짜를 확인하세요.");
  return match[1];
}

export function resolveField(code:InfoCode,values:Values,section:Section) {
  const {kind,property}=code;
  const instruction=codeOf(code);
  function result() {
    switch (kind) {
      case "DOCPROPERTY": {
        const matches=values.properties.filter(p=>p.name.toLowerCase()===property.toLowerCase());
        if (matches.length!==1) throw Error("속성이 없거나 이름이 중복됩니다.");
        return matches[0].value;
      }
      case "FILENAME": return documentName(values.filename);
      case "AUTHOR": return values.author;
      case "TITLE": return values.title;
      case "SUBJECT": return values.subject;
      case "SECTION": return String(section.section);
      case "SECTIONPAGES":
        if (!section.pages) throw Error("이 구역의 전체 쪽을 확인할 수 없습니다.");
        return String(section.pages);
      default: return metadataDate(values[kind]);
    }
  }
  return {instruction,value:result()};
}

export function pageCounts(count:number,total:number,pages:{page:number;sections:number[]}[]) {
  if (!Number.isInteger(total)||total<1||pages.length!==total) return [];
  const result=Array<number>(count).fill(0);
  const seen=new Set<number>();
  for (const {page,sections} of pages) {
    if (!Number.isInteger(page)||page<0||page>=total||seen.has(page)||!sections.length) return [];
    seen.add(page);
    for (const n of new Set(sections)) {
      if (!Number.isInteger(n)||n<1||n>count) return [];
      result[n-1]++;
    }
  }
  return result;
}
