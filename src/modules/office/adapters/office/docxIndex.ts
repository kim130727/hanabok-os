export const locales={
  "ko-KR":{name:"한국어",id:1042},
  "en-US":{name:"영어",id:1033},
  "sv-SE":{name:"스웨덴어",id:1053}
};
export type Locale=keyof typeof locales;
export type Mark={main:string;sub:string;see:string;bookmark:string};
export type Item=Mark&{page:string};
export type Row={level:0|1|2;label:string;refs:string};
export type Draft=Mark&{mode:"mark"|"index"|"cite";at:number;include:boolean;locale:Locale;heads:boolean;source:string};
export const empty={main:"",sub:"",see:"",bookmark:""};

function clean(s:string) {
  if (/["\\\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)||s.length>160)
    throw Error("160자 이내로 입력하고 큰따옴표, 역슬래시, 제어 문자는 제외하세요.");
  return s.trim().normalize();
}
export function markCode(mark:Mark) {
  const [main,sub,see,bookmark]=[mark.main,mark.sub,mark.see,mark.bookmark].map(clean);
  if (!main||/[:;]/.test(main+sub)) throw Error("기본 항목을 입력하고 항목명에서 콜론과 세미콜론을 제외하세요.");
  if (see&&bookmark) throw Error("교차 참조와 페이지 범위 중 하나만 선택하세요.");
  return 'XE "'+main+(sub?":"+sub:"")+'"'+(see?' \\t "'+see+'"':bookmark?' \\r "'+bookmark+'"':"");
}
export function readMark(code:string):Mark {
  const m=/^\s*XE\s+"([^"\\]+)"(?:\s+\\([rt])\s+(?:"([^"\\]+)"|([^\s"\\]+)))?\s*$/i.exec(code);
  if (!m) throw Error("지원하지 않는 XE 필드가 있어 전체 색인을 계산할 수 없습니다.");
  const [main,sub="",...extra]=m[1].split(":").map(v=>v.trim().normalize());
  if (extra.length||(m[1].includes(":")&&!sub)) throw Error("기본 항목과 하위 한 수준만 지원합니다.");
  const value=(m[3]??m[4]??"").trim();
  const mark={main,sub,bookmark:m[2]?.toLowerCase()==="r"?value:"",see:m[2]?.toLowerCase()==="t"?value:""};
  markCode(mark);
  return mark;
}
export function citation(tag:string) {
  if (!/^[\p{L}\p{N}_.-]{1,128}$/u.test(tag)) throw Error("지원되는 인용 원본을 선택하세요.");
  return "CITATION "+tag;
}
export function indexCode(locale:Locale,heads:boolean) {
  if (!Object.hasOwn(locales,locale)) throw Error("정렬 언어를 선택하세요.");
  return "INDEX"+(heads?' \\h "A"':"")+" \\z "+locales[locale].id;
}
export function indexOptions(code:string) {
  for (const locale of Object.keys(locales) as Locale[])
    for (const heads of [true,false]) if (code.trim()===indexCode(locale,heads)) return {locale,heads};
  throw Error("이 색인의 필드 옵션은 갱신할 수 없습니다.");
}
function heading(label:string,locale:Locale) {
  const first=Array.from(label)[0].toLocaleUpperCase(locale);
  const offset=first.charCodeAt(0)-0xac00;
  if (offset>=0&&offset<11172) return "ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ"[Math.floor(offset/588)];
  if (!/^\p{L}/u.test(first)) return "#";
  if (locale==="sv-SE"&&["Å","Ä","Ö"].includes(first)) return first;
  return first.normalize("NFD")[0];
}
export function indexRows(items:Item[],locale:Locale,heads:boolean) {
  if (!items.length) throw Error("본문에 색인 항목을 먼저 표시하세요.");
  const byMain=new Map<string,Map<string,Set<string>>>();
  for (const {main,sub,see,page} of items) {
    const group=byMain.get(main)??new Map<string,Set<string>>();
    const refs=group.get(sub)??new Set<string>();
    refs.add(see||page);
    group.set(sub,refs);
    byMain.set(main,group);
  }
  const {compare}=new Intl.Collator(locale,{numeric:true});
  const rows:Row[]=[];
  let last="";
  for (const label of [...byMain.keys()].sort(compare)) {
    const key=heading(label,locale);
    if (heads&&key!==last) rows.push({label:key,level:0,refs:""});
    last=key;
    const group=byMain.get(label)!;
    const refs=(s:string)=>[...group.get(s)??[]].sort(compare).join(", ");
    rows.push({label,level:1,refs:refs("")});
    for (const sub of [...group.keys()].filter(Boolean).sort(compare))
      rows.push({label:sub,level:2,refs:refs(sub)});
  }
  return rows;
}
