import {validateFormatString} from "./xlsxFormatString.js";
const dates={
  "ko-KR":'[$-412]yyyy"년" m"월" d"일" dddd',
  "en-US":"[$-409]mmmm d, yyyy",
  "ja-JP":'[$-411]yyyy"年"m"月"d"日" dddd',
};
function integer(value,min,max) {
  if (!Number.isInteger(value) || value<min || value>max)
    throw Error(min+"~"+max+" 사이의 정수를 입력하세요.");
  return value;
}

// Generate only the chosen display rule. Neither values nor formulas are
// parsed as format codes, including the fourth (text) section.
export function numberCode({kind,code,prefix="품목 ",places=3,digits=3,denominator=8,threshold=100,locale="ko-KR"}) {
  switch (kind) {
    case "custom":return validateFormatString(code);
    case "parentheses":return "#,##0.00;(#,##0.00);0.00;@";
    case "red":return "#,##0.00;[Red]-#,##0.00;0.00;@";
    case "hideZero":return "#,##0.00;-#,##0.00;;@";
    case "prefix":
      if (typeof prefix!=="string" || !prefix.trim() || prefix.length>32 ||
        /["\u0000-\u001f\ufffe\uffff]|_x[0-9a-f]{4}_/i.test(prefix) || /[\ud800-\udfff]/u.test(prefix))
        throw Error("접두사는 큰따옴표, 제어 문자, XML 이스케이프를 제외한 1~32자로 입력하세요.");
      return 'General;General;General;"'+prefix+'"@';
    case "optional":return "#,##0."+"#".repeat(integer(places,1,12));
    case "significant":
      integer(digits,1,15);
      return "0"+(digits>1?"."+"0".repeat(digits-1):"")+"E+00";
    case "fraction":
      integer(denominator,2,999);
      return "# "+"?".repeat(String(denominator).length)+"/"+denominator;
    case "condition":
      integer(threshold,1,999999999);
      return "[Blue][>="+threshold+"]#,##0.00;[Red][<"+threshold+"]#,##0.00;General;@";
    case "date":
      if (typeof locale!=="string" || !Object.hasOwn(dates,locale)) throw Error("날짜 언어를 선택하세요.");
      return dates[locale];
    case "elapsed":return "[h]:mm:ss";
    default:throw Error("지원하지 않는 숫자 형식입니다.");
  }
}
