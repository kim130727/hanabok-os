// Composition belongs to one focused input. Never replay compositionend as typed text.
export function createDocxIme<T>() {
  let target: T | undefined;
  let lastVersion: string | undefined;
  return {
    start(input: T) { target = input; },
    active() { return target !== undefined; },
    finish(input: T) {
      if (target !== input) return false;
      target = undefined;
      return true;
    },
    changed(version: string) {
      if (version && lastVersion === version) return false;
      lastVersion = version;
      return true;
    },
  };
}

export interface DocxStoryField {
  part: string;
  box: number;
  index: number;
  text: string;
}

export function replaceStoryText(value: string) {
  if (/[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value)) {
    throw new Error("입력할 수 없는 문자가 있습니다.");
  }
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

type Located = DocxStoryField & {start:number; end:number};

// Restrict editing to ordinary text runs. Keep all other XML byte ranges intact.
export function locate(part: string, xml: string): Located[] {
  if (xml.includes("<!--") || xml.includes("<![CDATA[") || xml.includes("<w:documentProtection")) return [];
  const header = /^word\/header\d+\.xml$/.test(part);
  if (!header && !xml.includes("<w:txbxContent")) return [];
  if (/<w:(?:sdt|fldChar|fldSimple|del|ins|vanish|permStart)\b|<mc:AlternateContent\b/.test(xml)) return [];
  const fields: Located[] = [];
  let box = 0, current = 0, index = 0;
  for (const match of xml.matchAll(/<w:txbxContent\b[^>]*>|<\/w:txbxContent>|<w:t\b(?![^>]*\/>)[^>]*>([^<]*)<\/w:t>/g)) {
    if (match[0].startsWith("<w:txbxContent")) {
      current = ++box;
      continue;
    }
    if (match[0] === "</w:txbxContent>") {
      current = 0;
      continue;
    }
    if (!header && !current) continue;
    const raw = match[1];
    if (/&#|[\r\n\t]/.test(raw)) return [];
    const text = raw.replaceAll("&lt;","<").replaceAll("&gt;",">").replaceAll("&quot;",'"')
      .replaceAll("&apos;","'").replaceAll("&amp;","&");
    if (index >= 200 || text.length > 10000) return [];
    fields.push({part,box:current,index:index++,text,start:match.index!,end:match.index!+match[0].length});
  }
  return fields;
}

export function patchStoryXml(part:string, xml:string, changes:ReadonlyMap<DocxStoryField,string>) {
  const fields = locate(part,xml);
  const replacements = [];
  for (const [field,value] of changes) {
    if (field.part !== part) continue;
    const actual = fields[field.index];
    if (!actual || actual.box !== field.box || actual.text !== field.text)
      throw new Error("머리글 또는 텍스트 상자가 변경되어 저장을 중단했습니다.");
    const original = xml.slice(actual.start,actual.end);
    const tag = original.slice(0,original.indexOf(">")).replace(/\s+xml:space=(?:"[^"]*"|'[^']*')/g,"");
    replacements.push({...actual, replacement:tag+' xml:space="preserve">'+replaceStoryText(value)+"</w:t>"});
  }
  let result = "", cursor = 0;
  for (const item of replacements.sort((a,b)=>a.start-b.start)) {
    result += xml.slice(cursor,item.start)+item.replacement;
    cursor = item.end;
  }
  return result + xml.slice(cursor);
}
