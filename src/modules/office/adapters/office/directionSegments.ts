// Inline spans inherit bidi resolution from the run. Do not reverse text,
// isolate punctuation or insert directional marks into the logical string.
export function directionSegments(text: string) {
  const arabic = /\p{Script=Arabic}/u.test(text) && /\p{Number}/u.test(text);
  const hebrew = /\p{Script=Hebrew}/u.test(text) && /\p{Script=Latin}/u.test(text);
  return text.split(/([\p{Ps}\p{Pe}])/u).filter(Boolean).map(value => {
    if (/^[\p{Ps}\p{Pe}]$/u.test(value))
      return {text:value, command:"docx.277", title:"원문 괄호 "+value};
    if (arabic) return {text:value, command:"docx.273", title:"아랍어와 숫자"};
    if (hebrew) return {text:value, command:"docx.274", title:"히브리어와 라틴 문자"};
    return {text:value,command:undefined,title:undefined};
  });
}
