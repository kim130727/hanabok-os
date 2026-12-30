export type Preferences={dictionary:string[];exceptions:string[];quotes:boolean;capitals:boolean};
export type Span={start:number;end:number};
export type Paragraph={value:string;skip:Span[];marks:Span[];enabled:boolean};
export type Finding=Span&{at:number;word:string;suggestion:string;key:string};
export const defaults:Preferences={dictionary:[],exceptions:[],quotes:false,capitals:false};
export const wordKey=(value:string)=>value.trim().normalize("NFC").toLowerCase();
export function addWord(list:string[],value:string) {
  const word=value.trim().normalize("NFC");
  if (word.length>80||!/^[\p{L}\p{N}][\p{L}\p{N}\p{M}'’._-]*$/u.test(word))
    throw Error("공백 없이 1~80자의 단어를 입력하세요.");
  if (list.some(w=>wordKey(w)===wordKey(word))) throw Error("이미 등록한 단어입니다.");
  if (list.length>=500) throw Error("목록마다 500개까지 등록할 수 있습니다.");
  return [...list,word];
}
export function readPreferences(raw:string|null):Preferences {
  try {
    const parsed=JSON.parse(raw??"null");
    function words(values:unknown) {
      if (!Array.isArray(values)||values.length>500) return [];
      let list:string[]=[];
      for (const value of values) {
        if (typeof value!=="string") continue;
        try {list=addWord(list,value);} catch { /* Ignore malformed local entries. */ }
      }
      return list;
    }
    return {dictionary:words(parsed?.dictionary),exceptions:words(parsed?.exceptions),
      quotes:parsed?.quotes===true,capitals:parsed?.capitals===true};
  } catch {return defaults;}
}

// Only report imported spell markers or known mistakes. An unfamiliar
// word by itself is not evidence that the spelling is wrong.
const mistakes=new Map([
  ["teh","the"],["recieve","receive"],["adress","address"],["wierd","weird"],["seperate","separate"],
  ["occured","occurred"],["definately","definitely"],["langauge","language"],["documment","document"],
  ["됬다","됐다"],["됬습니다","됐습니다"],["어의없다","어이없다"],["할께요","할게요"],
  ["몇일","며칠"],["금새","금세"],["웬지","왠지"],["컨텐츠","콘텐츠"],["설겆이","설거지"],
]);
const words=/[\p{L}\p{N}][\p{L}\p{N}\p{M}]*(?:['’_-][\p{L}\p{N}\p{M}]+)*/gu;
const addresses=/(?:https?:\/\/|www\.)\S+|[^\s@]{1,64}@[^\s@]+\.[^\s@]+/giu;
function exclusions(p:Paragraph) {
  const spans=[...p.skip,...Array.from(p.value.matchAll(addresses),m=>({start:m.index,end:m.index+m[0].length}))];
  return spans.sort((a,b)=>a.start-b.start);
}
function cursor(spans:Span[]) {
  let i=0;
  return (start:number,end:number)=>{
    while (i<spans.length&&spans[i].end<=start) i++;
    return i<spans.length&&spans[i].start<end;
  };
}
export function findings(paragraphs:Paragraph[],dictionary:string[],once:Set<string>,all:Set<string>) {
  const known=new Set(dictionary.map(wordKey));
  const result:Finding[]=[];
  for (const [at,p] of paragraphs.entries()) {
    if (!p.enabled) continue;
    const skip=cursor(exclusions(p)),marked=cursor(p.marks);
    for (const match of p.value.matchAll(words)) {
      const word=match[0],start=match.index,end=start+word.length;
      const key=at+"-"+start+"-"+end;
      if (skip(start,end)||once.has(key)) continue;
      const normalized=wordKey(word);
      const suggestion=mistakes.get(normalized)??"";
      if ((!suggestion&&!marked(start,end))||known.has(normalized)||all.has(normalized)) continue;
      result.push({at,start,end,key,word,suggestion});
    }
  }
  return result;
}

// Replacements are one UTF-16 unit for one unit so original run offsets,
// formatting boundaries, and comment anchors remain valid.
export function correct(p:Paragraph,settings:Preferences) {
  const {value}=p;
  if (!p.enabled||(!settings.quotes&&!settings.capitals)) return value;
  const exceptions=new Set(settings.exceptions.map(wordKey));
  const spans=exclusions(p);
  if (exceptions.size) for (const word of value.matchAll(words)) {
    if (exceptions.has(wordKey(word[0]))) spans.push({start:word.index,end:word.index+word[0].length});
  }
  const skip=cursor(spans.sort((a,b)=>a.start-b.start));
  let sentence=true;
  return value.replace(/["']|[.!?。！？]|[\p{L}\p{N}]/gu,(c:string,index:number)=>{
    const blocked=skip(index,index+c.length);
    const left=value[index-1]??"",right=value[index+1]??"";
    if (c==="'"||c==='"') {
      if (!settings.quotes||blocked||/[0-9]/.test(left)) return c;
      const open=!left||/[\s([{<“‘—]/u.test(left);
      return c==="'"?(open?"‘":"’"):(open?"“":"”");
    }
    if (/[.!?。！？]/u.test(c)) {
      if (!blocked&&(!right||/[\s'")\]”’]/u.test(right))) sentence=true;
      return c;
    }
    const upper=sentence&&!blocked&&settings.capitals&&/[a-z]/.test(c);
    sentence=false;
    return upper?c.toUpperCase():c;
  });
}
