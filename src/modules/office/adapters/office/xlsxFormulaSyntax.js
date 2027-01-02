// Offsets include the leading "=" and use the input's UTF-16 selection units.
// Leave names, function signatures and extension syntax to the WASM parser.
const failure=(offset,message)=>({offset,message:"수식 "+(offset+1)+"번째 위치 · "+message});
const atom=/^(?:\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})$/;
const constant=/^(?:[+-]?\s*(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?%?|TRUE|FALSE|"(?:[^"]|"")*"|#(?:N\/A|DIV\/0!|NAME\?|[A-Z0-9_]+!))$/i;
const tokenPattern=/(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?|[\p{L}_$\\][\p{L}\p{N}_.\\$]*|#(?:N\/A|DIV\/0!|NAME\?|[A-Z0-9_]+!)|<>|>=|<=|\S/giu;
function scan(input) {
  const tokens=[],stack=[];
  const re=new RegExp(tokenPattern);
  re.lastIndex=1;
  let match,array;
  while ((match=re.exec(input))) {
    const at=match.index,c=match[0],prev=tokens.at(-1)?.text;
    // Oversized literals otherwise silently become text in the editor.
    // Do not limit computed results, e.g. 10^308 is a valid calculation.
    if (/^[.0-9]/.test(c) && Number(c)>9.99999999999999e307)
      return {error:failure(at,"입력 가능한 숫자 범위를 초과했습니다.")};
    if (c==="[") return {}; // Structured and external references have their own escaping.
    if (c==='"'||c==="'") {
      let i=at+1;
      for (;i<input.length;i++) if (input[i]===c) {
        if (input[i+1]!==c) break;
        i++;
      }
      if (i===input.length) return {error:failure(at,c==='"'?"문자열의 큰따옴표를 닫으세요.":"시트 이름의 작은따옴표를 닫으세요.")};
      if (c==="'" && !/^\s*[:!]/.test(input.slice(i+1)))
        return {error:failure(i+1,"시트 이름 뒤에 !와 참조를 입력하세요.")};
      re.lastIndex=i+1;
    } else if (c==="{" || c==="(") {
      if (array) return {error:failure(at,"배열에는 상수만 넣으세요.")};
      if (c==="{") array={columns:1,width:0,start:at+1};
      stack.push({c,at,group:c==="(" && !(prev && /[\p{L}\d_)]$/u.test(prev))});
    } else if (array && [",",";","}"].includes(c)) {
      if (["{",",",";"].includes(prev)) return {error:failure(at,"배열 값이 비어 있습니다.")};
      const value=input.slice(array.start,at).trim();
      if (!constant.test(value)) return {error:failure(input.indexOf(value,array.start),"배열에는 상수만 넣으세요.")};
      array.start=at+1;
      if (c===",") array.columns++;
      else {
        if (array.width && array.width!==array.columns) return {error:failure(at,"배열의 각 행에 같은 수의 값을 넣으세요.")};
        array.width=array.columns;
        array.columns=1;
        if (c==="}") {array=undefined;stack.pop();}
      }
    } else if (c===")" || c==="}") {
      if (c==="}" || stack.at(-1)?.c!=="(") return {error:failure(at,"닫는 괄호를 확인하세요.")};
      if (prev==="," && stack.at(-1).group) return {error:failure(at,"합집합의 다음 참조가 필요합니다.")};
      stack.pop();
    } else if (c==="," && stack.at(-1)?.group && ["(",","].includes(prev)) {
      return {error:failure(at,"합집합에 참조가 필요합니다.")};
    }
    const needsValue=!prev || ["(","{",",",";","+","-","*","/","^","&","=",">","<",">=","<=","<>",":","!"].includes(prev);
    if (needsValue && ["%","^","*",":","/","&","="].includes(c)) return {error:failure(at,"연산자 앞에 값이나 참조가 필요합니다.")};
    if (needsValue && [")",","].includes(c) && prev!=="(" && prev!==",") return {error:failure(at,"연산자 뒤에 값이나 참조가 필요합니다.")};
    tokens.push({at,end:re.lastIndex,text:input.slice(at,re.lastIndex)});
  }
  if (stack.length) return {error:failure(stack.at(-1).at,"여는 괄호와 짝이 되는 괄호가 없습니다.")};
  if (!tokens.length || ["+","-","*","/","^","&","=",">","<",">=","<=","<>",":","!",","].includes(tokens.at(-1).text))
    return {error:failure(input.length,"수식 뒤에 값이나 참조가 필요합니다.")};
  return {tokens};
}

function point(text) {
  if (!atom.test(text)) return;
  const [,letters,digits]=text.replaceAll("$","").toUpperCase().match(/^([A-Z]+)(\d+)$/);
  const x=[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  if (x<=16384 && +digits<=1048576) return {x,y:+digits};
}

function rectangle(tokens,start) {
  const a=point(tokens[start].text);
  if (!a) return;
  const end=tokens[start+1]?.text===":"?start+2:start;
  const b=tokens[end] && point(tokens[end].text);
  if (!b) return;
  return {end,left:Math.min(a.x,b.x),right:Math.max(a.x,b.x),top:Math.min(a.y,b.y),bottom:Math.max(a.y,b.y)};
}

function cell(col,row) {
  let name="";
  for (;col;col=Math.floor((col-1)/26)) name=String.fromCharCode(65+(col-1)%26)+name;
  return name+row;
}

// 0.6.1 otherwise commits space intersections as plain text. Only lower
// unqualified A1 rectangles. Never interpret spaces inside quoted literals.
function intersect(input,tokens) {
  let result="",offset=1;
  for (let i=0;i<tokens.length;i++) {
    const a=rectangle(tokens,i);
    if (!a) continue;
    const start=i;
    i=a.end;
    while (tokens[i+1] && /^ +$/.test(input.slice(tokens[i].end,tokens[i+1].at))) {
      const b=rectangle(tokens,i+1);
      if (!b || tokens[b.end+1]?.text==="!") break;
      if (["!",":"].includes(tokens[start-1]?.text) || ["#",":"].includes(tokens[b.end+1]?.text))
        return {error:failure(tokens[i].end,"현재 시트의 A1 참조로 교집합을 입력하세요.")};
      a.left=Math.max(a.left,b.left);
      a.right=Math.min(a.right,b.right);
      a.top=Math.max(a.top,b.top);
      a.bottom=Math.min(a.bottom,b.bottom);
      i=b.end;
    }
    if (i===a.end) continue;
    const first=cell(a.left,a.top),last=cell(a.right,a.bottom);
    const common=a.left>a.right || a.top>a.bottom?"#NULL!":first===last?first:first+":"+last;
    result+=input.slice(offset,tokens[start].at)+common;
    offset=tokens[i].end;
  }
  if (offset>1) return {expression:result+input.slice(offset)};
  return {};
}

const prefix='IF(N("hanabok.xlsx.intersect:';
function analyze(input) {
  if (!input.startsWith("=")) return {};
  if (input.length>8193) return {error:failure(8193,"수식이 8,192자를 초과했습니다.")};
  const {tokens,error}=scan(input);
  if (!tokens || !input.includes(" ")) return {error};
  const lowered=intersect(input,tokens);
  if (!lowered.expression) return lowered;
  const source=input.slice(1);
  const formula=prefix+source.replaceAll('"','""')+'"),0,'+lowered.expression+')';
  if (source.length>230 || formula.length>8192)
    return {error:failure(231,"교집합 수식은 230자까지 지원합니다.")};
  return {formula};
}

export function formulaIssue(input) {
  return analyze(input).error;
}

export function syntaxCommit(input) {
  const {formula,error}=analyze(input);
  if (error) return {action:"refuse",message:error.message};
  return formula?{action:"replace",input:"="+formula}:{action:"accept"};
}

export function prepareIntersection(formula) {
  return formula.includes(" ")?analyze("="+formula).formula??formula:formula;
}

export function originalIntersection(formula) {
  if (!formula.startsWith(prefix)) return formula;
  const match=/^((?:""|[^"])*)"\),0,/.exec(formula.slice(prefix.length));
  if (!match) return formula;
  const source=match[1].replaceAll('""','"');
  // An edited expression or a lookalike supplied by the document is not ours.
  return prepareIntersection(source)===formula?source:formula;
}
