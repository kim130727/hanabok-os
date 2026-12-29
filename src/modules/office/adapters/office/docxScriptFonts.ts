export const scripts = [
  {key:"ascii", label:"영문·숫자", theme:"asciiTheme", suffix:"Ascii", sample:"ABC 123", id:"docx.291"},
  {key:"hAnsi", label:"확장 라틴", theme:"hAnsiTheme", suffix:"HAnsi", sample:"École", id:"docx.292"},
  {key:"eastAsia", label:"동아시아", theme:"eastAsiaTheme", suffix:"EastAsia", sample:"한글 漢字", id:"docx.293"},
  {key:"cs", label:"복합 문자", theme:"cstheme", suffix:"Bidi", sample:"العربية", id:"docx.294"},
] as const;

export type Script = typeof scripts[number];
export type FontChoice = {mode:"keep"|"direct"|"major"|"minor"; name:string};
export type FontSettings = Record<Script["key"],FontChoice> & {size:string;bold:string;italic:string};
export const fontAliases:Record<string,string> = {
  "김정철고딕":"KimjungchulGothic", "김정철명조":"KimjungchulMyungjo",
  "김정철손글씨":"KimjungchulScript", "맑은 고딕":"Malgun Gothic",
  "굴림":"Gulim", "바탕":"Batang",
};

export function fontName(raw:string,aliases:Map<string,string>) {
  const value=raw.trim();
  const name=aliases.get(value) ?? value;
  if (!name || name.length>65 || /[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(name))
    throw Error("글꼴 이름을 1~65자로 입력하세요.");
  return name;
}

export function complexSize(raw:string) {
  const points=Number(raw);
  if (!Number.isInteger(points*2) || points<1 || points>400)
    throw Error("복합 문자 크기를 1~400pt 사이에서 0.5pt 단위로 입력하세요.");
  return String(points*2);
}

// Direct and theme values are mutually exclusive for edited slots.
// Leave all attributes of untouched slots (including fallback names) intact.
export function fontChange(slot:Script,choice:FontChoice,aliases:Map<string,string>) {
  if (choice.mode==="keep") return null;
  return choice.mode==="direct"
    ? {set:slot.key,remove:slot.theme,value:fontName(choice.name,aliases)}
    : {set:slot.theme,remove:slot.key,value:choice.mode+slot.suffix};
}
