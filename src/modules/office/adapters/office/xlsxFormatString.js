// Keep the source intact for OOXML. Only unquoted and unescaped tokens
// participate in section boundaries, padding, scaling and placeholders.
const digit=token=>["0","#","?"].includes(token.kind);
function parse(code) {
  if (typeof code!=="string" || !code.trim() || code.length>255)
    throw Error("숫자 형식은 1~255자로 입력하세요.");
  if (/[\u0000-\u001f\ufffe\uffff\ud800-\udfff]|_x[0-9a-f]{4}_/iu.test(code))
    throw Error("제어 문자나 XML 이스케이프는 사용할 수 없습니다.");
  const sections=[[]],chars=Array.from(code);
  let tokens=sections[0];
  for (let i=0;i<chars.length;i++) {
    const ch=chars[i];
    if (ch===";") {
      if (sections.length===4) throw Error("서식 구역은 최대 4개입니다.");
      tokens=[];
      sections.push(tokens);
    } else if (ch==='"') {
      const end=chars.indexOf('"',i+1);
      if (end<0) throw Error("닫는 큰따옴표가 필요합니다.");
      tokens.push({kind:"literal",text:chars.slice(i+1,end).join("")});
      i=end;
    } else if (ch==="\\" || ch==="_" || ch==="*") {
      if (++i===chars.length) throw Error(ch+" 뒤에 문자를 입력하세요.");
      if (ch==="*" && tokens.some(t=>t.kind==="*")) throw Error("구역마다 별표를 한 번만 사용하세요.");
      tokens.push({kind:ch==="\\"?"literal":ch,text:chars[i]});
    } else if ("0#?.,%@".includes(ch)) tokens.push({kind:ch,text:ch});
    else if (" +-$()!^&'~{}=<>:".includes(ch)) tokens.push({kind:"literal",text:ch});
    else throw Error("문자 "+ch+"는 큰따옴표로 감싸거나 백슬래시 뒤에 입력하세요.");
  }
  return sections.map((part,index)=>{
    const count=kind=>part.filter(t=>t.kind===kind).length;
    const numeric=part.some(digit);
    if (index===3 && (numeric || count(".") || count(",") || count("%")))
      throw Error("네 번째 구역에는 텍스트 서식을 입력하세요.");
    if (count("@") && (numeric || index!==sections.length-1 || count("@")>1))
      throw Error("텍스트 자리 @는 마지막 구역에 숫자와 분리해 한 번만 입력하세요.");
    if (!numeric && (count(".") || count(",") || count("%")))
      throw Error("숫자 자릿수가 필요합니다.");
    if (count("%")>1) throw Error('한 구역에 배율 기호 %는 하나만 쓸 수 있습니다. 두 번째 기호는 "%"로 감싸세요.');
    if (count(".")>1) throw Error("구역마다 소수점을 한 번만 사용하세요.");
    const point=part.findIndex(t=>t.kind===".");
    const split=point===-1?part.length:point;
    let scale=0,group=false;
    for (let i=0;i<part.length;i++) {
      if (part[i].kind!==",") continue;
      if (!i || !digit(part[i-1])) throw Error("쉼표 앞에 숫자 자리가 필요합니다.");
      let end=i+1;
      while (part[end]?.kind===",") end++;
      if (end<split && digit(part[end])) {
        if (end!==i+1) throw Error("그룹 구분에는 쉼표 하나를 사용하세요.");
        group=true;
      } else {
        if (part.slice(end, i<split?split:undefined).some(digit))
          throw Error("스케일 쉼표는 자릿수 끝에 입력하세요.");
        scale+=end-i;
      }
      i=end-1;
    }
    const decimals=part.slice(split).filter(digit).length;
    if (decimals>30 || scale>10) throw Error("소수 자릿수 또는 배율이 너무 큽니다.");
    return {part,split,decimals,group,scale,percent:count("%"),text:!!count("@")};
  });
}

export function validateFormatString(code) {
  parse(code);
  return code;
}

// Approximate the available column width in characters for the dialog.
// Excel uses the actual font metrics for '*' and '_'.
export function previewFormatString(code,value,width=18) {
  const sections=parse(code);
  const text=sections.find(s=>s.text);
  const numeric=sections.filter((s,i)=>i<3 && !s.text);
  const isText=typeof value==="string";
  const section=isText?(text??sections[3]):value<0?(numeric[1]??numeric[0]):
    value===0?(numeric[2]??numeric[0]):numeric[0];
  if (!section) return String(value);
  const {part,split,decimals,group,percent,scale}=section;
  const output=part.map(t=>t.kind==="@"?String(value):t.kind==="_"?" ":["*",","].includes(t.kind)?"":t.text);
  if (part.some(digit)) {
    const amount=Math.abs(value)*10**(percent*2-scale*3);
    const [whole,decimal=""]=amount.toLocaleString("en-US",{useGrouping:false,minimumFractionDigits:decimals,maximumFractionDigits:decimals}).split(".");
    let left=whole==="0"?"":whole;
    let first=-1;
    for (let i=split-1;i>=0;i--) {
      if (!digit(part[i])) continue;
      first=i;
      output[i]=left.slice(-1) || (part[i].kind==="0"?"0":part[i].kind==="?"?" ":"");
      left=left.slice(0,-1);
    }
    if (first>=0) output[first]=left+output[first];
    else if (split<part.length) output[split]=left+".";
    if (group) {
      let size=0;
      for (let i=split-1;i>=0;i--) {
        if (!digit(part[i])) continue;
        output[i]=[...output[i]].reverse().map(n=>{
          if (n===" ") return n;
          const separator=size>0 && size%3===0;
          size++;
          return separator?n+",":n;
        }).reverse().join("");
      }
    }
    let j=decimals,show=false;
    for (let i=part.length-1;i>split;i--) {
      if (!digit(part[i])) continue;
      const n=decimal[--j];
      show ||= n!=="0" || part[i].kind==="0";
      output[i]=show?n:part[i].kind==="?"?" ":"";
    }
    if (value<0 && numeric.length===1) output.unshift("-");
  }
  const fill=part.findIndex(t=>t.kind==="*");
  if (fill>=0) output[fill+output.length-part.length]=part[fill].text.repeat(Math.max(0,Math.min(80,width)-output.join("").length));
  return output.join("");
}
