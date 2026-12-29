export const metrics = {
  spacing: {label:"자간",unit:"pt",step:0.05,min:-100,max:100,factor:20,ids:["docx.301","docx.302"]},
  kern: {label:"커닝 시작 크기",unit:"pt",step:0.5,min:0,max:400,factor:2,ids:["docx.303"]},
  w: {label:"장평",unit:"%",step:1,min:1,max:600,factor:1,ids:["docx.304","docx.305"]},
  position: {label:"기준선 이동",unit:"pt",step:0.5,min:-200,max:200,factor:2,ids:["docx.306","docx.307"]},
} as const;
export const languages = {val:"기본 언어",eastAsia:"동아시아 언어",bidi:"양방향 언어"} as const;
export type Metric=keyof typeof metrics;
export type Language=keyof typeof languages;
export const metricKeys=Object.keys(metrics) as Metric[];
export const languageKeys=Object.keys(languages) as Language[];
export type Fields=Record<Metric|Language,string>;
export type Width="keep"|"full"|"half";
export type Typography={fields:Fields; width:Width; clear:boolean};
export const emptyFields:Fields={spacing:"",kern:"",w:"",position:"",val:"",eastAsia:"",bidi:""};

export function encodeMetric(key:Metric,raw:string) {
  const {factor,min,max,step,label,unit}=metrics[key];
  const n=Number(raw);
  const encoded=Math.round(n*factor);
  if (!raw.trim() || !Number.isFinite(n) || n<min || n>max || Math.abs(encoded-n*factor)>1e-8)
    throw Error(label+" 값을 "+min+"~"+max+unit+" 사이에서 "+step+unit+" 단위로 입력하세요.");
  return String(encoded);
}

export function languageTag(value:string) {
  try {
    const [tag]=Intl.getCanonicalLocales(value.trim());
    if (tag && tag.length<=84) return tag;
  } catch { /* Surface a localized error instead of an engine-specific message. */ }
  throw Error("언어 태그를 ko-KR, en-US, ar-SA 형식으로 입력하세요.");
}

// Limit conversion to the explicit ASCII/fullwidth pairs. NFKC would also
// rewrite unrelated compatibility characters such as circled numbers.
export function convertWidth(text:string,width:Width) {
  if (width==="keep") return text;
  if (width==="full") return text.replace(/[\x20-\x7e]/g,c=>
    c===" "?"\u3000":String.fromCharCode(c.charCodeAt(0)+0xfee0));
  return text.replace(/[\u3000\uff01-\uff5e]/g,c=>
    c==="\u3000"?" ":String.fromCharCode(c.charCodeAt(0)-0xfee0));
}

export function previewMetrics(fields:Fields,current:Fields,points:number,clear:boolean) {
  function value(key:Metric,fallback=0) {
    const raw=fields[key] || (clear?"":current[key]);
    if (!raw || !Number.isFinite(Number(raw))) return fallback;
    return Math.max(metrics[key].min,Math.min(metrics[key].max,Number(raw)));
  }
  const threshold=value("kern");
  return {spacing:value("spacing"),scale:value("w",100)/100,offset:-value("position"),
    kerning:threshold>0 && points>=threshold?"normal" as const:"none" as const};
}
