export const formats={any:"제한 없음",b:"굵게",i:"기울임",u:"밑줄"};
export type Format=keyof typeof formats;
export type Piece={start:number;end:number;b:boolean;i:boolean;u:boolean};
export type Row={label:string;area:"body"|"header"|"note";value:string;pieces:Piece[]};
export type Range={at:number;start:number;end:number};
export type Query={term:string;exact:boolean;whole:boolean;wild:boolean;format:Format;header:boolean;note:boolean;range?:Range};
export const initial:Query={term:"",exact:false,whole:false,wild:false,format:"any",header:false,note:false};
const segmenter=new Intl.Segmenter("ko",{granularity:"grapheme"});
const split=(text:string)=>Array.from(segmenter.segment(text),s=>s.segment);
const word=(s:string)=>/[\p{L}\p{N}\p{M}_]/u.test(s);
const star=Symbol("*"),one=Symbol("?");

function pattern(q:Query,fold:(s:string)=>string) {
  if (q.term.length>160) throw Error("찾을 내용은 160자 이내로 입력하세요.");
  const chars=split(q.term),tokens:(string|symbol)[]=[];
  for (let i=0;i<chars.length;i++) {
    const c=chars[i],next=chars[i+1];
    if (c==="^"&&["p","t","^"].includes(next)) {
      tokens.push(next==="p"?"\n":next==="t"?"\t":"^");
      i++;
    } else if (q.wild&&c==="\\"&&["*","?","\\"].includes(next)) tokens.push(chars[++i]);
    else if (q.wild&&c==="*") {
      if (tokens.at(-1)!==star) tokens.push(star);
    } else tokens.push(q.wild&&c==="?"?one:fold(c));
  }
  if (tokens.length===1&&tokens[0]===star) throw Error("*와 함께 찾을 글자나 ?를 입력하세요.");
  return tokens;
}

export function search(rows:Row[],q:Query) {
  const hits:Range[]=[];
  const fold=(s:string)=>q.exact?s.normalize():s.normalize().toLowerCase();
  const tokens=pattern(q,fold);
  if (!tokens.length) return hits;
  let budget=16000000;
  rows.forEach((row,at)=>{
    if (q.range?at!==q.range.at||row.area!=="body":(row.area==="header"&&!q.header)||(row.area==="note"&&!q.note)) return;
    const raw=row.value+"\n";
    const left=q.range?.start??0,right=q.range?.end??raw.length;
    if (left<0||right>raw.length||left>=right) return;
    budget-=raw.length*tokens.length;
    if (budget<0||raw.length>250000) throw Error("검색량이 많습니다. 범위를 좁히거나 검색어를 줄여 주세요.");
    const chars=split(raw),size=chars.length;
    const offsets=[0];
    for (const c of chars) offsets.push(offsets.at(-1)!+c.length);
    const normalized=chars.map(fold);
    const allowed=new Uint8Array(size);
    if (q.format==="any") allowed.fill(1);
    else {
      const format=q.format;
      const mask=new Uint8Array(raw.length);
      for (const part of row.pieces) if (part[format]) mask.fill(1,part.start,part.end);
      for (let i=0;i<size;i++) allowed[i]=+mask.subarray(offsets[i],offsets[i+1]).every(Boolean);
    }
    // Each suffix stores the end offset for every possible starting grapheme.
    // Two rolling rows keep wildcard matching bounded even with repeated stars.
    let next=new Int32Array(size+1),current=new Int32Array(size+1);
    for (let i=0;i<=size;i++) {
      next[i]=offsets[i]<=right&&(!q.whole||!word(chars[i]??""))?i:-1;
    }
    for (let k=tokens.length-1;k>=0;k--) {
      const t=tokens[k];
      current[size]=t===star?next[size]:-1;
      for (let i=size-1;i>=0;i--) {
        const any=allowed[i]&&chars[i]!=="\n"&&chars[i]!=="\t";
        if (t===star) {
          const longer=any?current[i+1]:-1;
          current[i]=longer>=0&&(next[i]<0||k===tokens.length-1&&!/\s/u.test(chars[i]))?longer:next[i];
        } else current[i]=(t===one?any:allowed[i]&&t===normalized[i])?next[i+1]:-1;
      }
      [next,current]=[current,next];
    }
    for (let i=0;i<size;) {
      const end=next[i];
      if (end<=i||offsets[i]<left||q.whole&&i>0&&word(chars[i-1])) {i++;continue;}
      if (hits.length>=10000) throw Error("검색 결과가 10,000건을 넘습니다. 범위를 좁혀 주세요.");
      hits.push({at,start:offsets[i],end:offsets[end]});
      i=end;
    }
  });
  return hits;
}

export function changes(rows:Row[],hits:Range[],replacement:string) {
  if (replacement.length>500||/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(replacement))
    throw Error("바꿀 내용은 제어 문자 없이 500자 이내로 입력하세요.");
  return hits.filter(({at,start,end})=>{
    const row=rows[at];
    return row.area==="body"&&end<=row.value.length&&row.value.slice(start,end)!==replacement;
  });
}
