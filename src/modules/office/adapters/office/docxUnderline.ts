import type { DocxEditorRef } from "@betteroffice/docx-react";

export const underlineOptions = [
  ["docx.281","single","단일 밑줄"], ["docx.282","words","단어만 밑줄"],
  ["docx.283","double","이중 밑줄"], ["docx.284","thick","굵은 밑줄"],
  ["docx.285","dotted","점선 밑줄"], ["docx.286","dashLong","긴 파선 밑줄"],
  ["docx.287","wave","물결 밑줄"], ["docx.288","wavyDouble","이중 물결 밑줄"],
] as const;
export type UnderlineStyle = typeof underlineOptions[number][1];

export async function underlineRange(api: DocxEditorRef, allowCaret=false) {
  await api.flushPendingInput();
  const info = await api.readSelectionInfo();
  if (!info?.paraId || (!allowCaret && !info.selectedText)) throw Error("본문 한 문단 안에서 글자를 선택하세요.");
  const {paraId,selectedText,before,after} = info;
  const read = await api.readParagraphs({paraIds:[paraId],view:"accepted"});
  if (!read.ok || read.paragraphs.length !== 1) throw Error("선택한 문단을 찾을 수 없습니다.");
  const {text,story} = read.paragraphs[0];
  if (text !== before+selectedText+after || read.paragraphs[0].atoms.length)
    throw Error("개체가 없는 한 문단 안에서 다시 선택하세요.");
  const start = before.length;
  return {version:read.version,text,story,paraId,start,end:start+selectedText.length};
}
export type UnderlineRange = Awaited<ReturnType<typeof underlineRange>>;

export function underlineSlices(texts:string[],start:number,end:number) {
  let offset=0;
  const slices=texts.flatMap((text,index)=>{
    const from=Math.max(0,start-offset);
    const to=Math.min(text.length,end-offset);
    offset+=text.length;
    return from<to ? [{index,start:from,end:to,text}] : [];
  });
  if (!slices.length || start<0 || end>offset) throw Error("글자를 다시 선택하세요.");
  return slices;
}
