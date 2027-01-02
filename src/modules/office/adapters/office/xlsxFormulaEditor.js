import {columnName} from "./xlsxDimensions.js";
import {position,rectangle} from "./xlsxRangeEdit.js";

// Use UTF-16 offsets so textarea selections, including Korean and emoji,
// line up with the source even when quotes or parentheses are incomplete.
function scan(text,separator) {
  const calls=[],stack=[],separators=[];
  let masked="",braces=0;
  for (let i=0;i<text.length;i++) {
    const ch=text[i];
    if (ch==='"' || ch==="'" || ch==="[") {
      const start=i,close=ch==="["?"]":ch;
      let depth=1;
      while (++i<text.length) {
        if (ch==="[" && text[i]==="[") depth++;
        if (text[i]!==close) continue;
        if (ch!=="[" && text[i+1]===close) {i++;continue;}
        if (--depth===0) break;
      }
      const part=text.slice(start,i+1);
      masked+=ch==="'"&&text[i+1]==="!"?"'".padEnd(part.length-1," ")+"'":" ".repeat(part.length);
      continue;
    }
    masked+=ch;
    if (ch==="{") braces++;
    if (ch==="}") braces=Math.max(0,braces-1);
    if (braces) continue;
    if (ch==="(") {
      const name=/([\p{L}_][\p{L}\d._]*)\s*$/u.exec(masked.slice(0,-1))?.[1]?.toUpperCase()??"";
      const call={name:name.replace(/^_XLFN\./,""),open:i,close:text.length,commas:[]};
      calls.push(call);
      stack.push(call);
    } else if (ch===")") {
      const call=stack.pop();
      if (call) call.close=i;
    } else if (ch===separator && stack.at(-1)?.name) {
      separators.push(i);
      stack.at(-1).commas.push(i);
    }
  }
  return {masked,calls,separators};
}

export function formulaContext(text,caret,separator=",") {
  const {calls}=scan(text,separator);
  const inside=calls.filter(c=>c.open<caret && c.close>=caret);
  const pair=calls.find(c=>c.close===caret-1)??inside.at(-1)??calls.find(c=>c.open===caret);
  const call=inside.reverse().find(c=>c.name)??pair;
  const args=[];
  if (call?.name) {
    let start=call.open+1;
    for (const end of [...call.commas,call.close]) {
      while (start<end && /\s/.test(text[start])) start++;
      args.push({start,end:Math.max(start,end-text.slice(start,end).match(/\s*$/)[0].length)});
      start=end+1;
    }
  }
  return {name:call?.name??"",args,index:call?.commas.filter(i=>i<caret).length??0,
    pair:pair && pair.close<text.length?[pair.open,pair.close]:null};
}

export function changeSeparator(text,from,to) {
  if (from===to) return text;
  const chars=text.split("");
  for (const i of scan(text,from).separators) chars[i]=to;
  return chars.join("");
}

function references(text) {
  const {masked}=scan(text,",");
  const refs=[];
  const pattern=/(?<![\p{L}\d_.$!])(?:(?:' *'|[\p{L}\d_.]+)!)?\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?(?![\p{L}\d_.$!(])/giu;
  for (const match of masked.matchAll(pattern)) {
    const at=match.index,end=at+match[0].length;
    const start=at+match[0].lastIndexOf("!")+1;
    const raw=text.slice(start,end);
    const sheet=start>at?text.slice(at,start-1).replace(/^'|'$/g,"").replaceAll("''","'"):null;
    if (sheet?.includes("[") || text[at-1]==="]") continue;
    try {refs.push({at,start,end,sheet,raw,area:rectangle(raw)});} catch { /* Not an A1 reference. */ }
  }
  return refs;
}

export function cycleReference(text,start,end) {
  const selected=references(text).filter(r=>start===end?start>=r.start && start<=r.end:r.start<end && r.end>start);
  if (!selected.length) throw Error("셀 주소 또는 범위를 선택하세요.");
  let result="",at=0;
  for (const ref of selected) {
    const changed=ref.raw.replace(/(\$?)([a-z]+)(\$?)(\d+)/gi,(_,col,letters,row,digits)=>
      (!col?"$":"")+letters+(row===col?"$":"")+digits);
    result+=text.slice(at,ref.start)+changed;
    at=ref.end;
  }
  result+=text.slice(at);
  return {text:result,start:selected[0].start,end:result.length-(text.length-selected.at(-1).end)};
}

export function sheetReference(name,input) {
  if (!name) throw Error("시트를 선택하세요.");
  const ref=input.trim().toUpperCase();
  rectangle(ref);
  return "'"+name.replaceAll("'","''")+"'!"+ref;
}

export function insertText(text,start,end,fragment) {
  const caret=start+fragment.length;
  return {text:text.slice(0,start)+fragment+text.slice(end),start:caret,end:caret};
}

// Only inspect explicit, local workbook references. Bound both the number
// of cells per step and the depth of a chain, and stop at a cycle.
export async function traceError(formula,sheetId,address,sheets,read) {
  const seen=new Set([sheetId+"!"+address]);
  let target;
  for (let n=0;n<16;n++) {
    const cells=[];
    for (const {area,sheet} of references(formula)) {
      const id=sheet?sheets.find(s=>s.name.toUpperCase()===sheet.toUpperCase())?.sheetId:sheetId;
      if (!id) continue;
      if (area.count+cells.length>64) throw Error("오류 추적은 단계마다 64셀까지 지원합니다.");
      for (let row=area.top;row<=area.bottom;row++) for (let col=area.left;col<=area.right;col++) {
        const a1=columnName(col+1)+(row+1);
        if (!seen.has(id+"!"+a1)) cells.push({sheetId:id,range:{kind:"a1",a1}});
      }
    }
    if (!cells.length) break;
    const values=await read(cells);
    const index=values.findIndex(c=>c.value.kind==="error");
    if (index<0) break;
    sheetId=cells[index].sheetId;
    address=cells[index].range.a1;
    seen.add(sheetId+"!"+address);
    target={sheetId,point:position(address)};
    formula=values[index].formula;
    if (!formula) break;
  }
  if (!target) throw Error("이동할 오류 참조 셀이 없습니다.");
  return target;
}
