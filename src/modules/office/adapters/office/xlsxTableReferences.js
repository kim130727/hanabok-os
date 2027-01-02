import {walk} from "./xlsxRangeParts.js";
import {position} from "./xlsxRangeEdit.js";
import {contains,escapeText,replace} from "./xlsxPasteParts.js";

export const folded=s=>s.normalize("NFC").toUpperCase();
export const columnToken=name=>"["+name.replace(/['#@[\]]/g,"'$&")+"]";

// A bracket can be a nested selector, a local column, or part of a workbook
// qualifier. Scan balanced selectors and leave quoted strings/sheet names alone.
function selector(text,start) {
  let depth=0;
  for (let i=start;i<text.length;i++) {
    if (text[i]==="'") i++;
    else if (text[i]==="[") depth++;
    else if (text[i]==="]" && --depth===0) return i+1;
  }
  throw Error("구조화 참조의 대괄호를 확인하세요.");
}

export function reviseFormula(text,local,table,from,to) {
  const key=folded(from),owner=folded(table);
  let out="";
  for (let i=0;i<text.length;) {
    const ch=text[i];
    if (ch==='"' || ch==="'") {
      const start=i++;
      while (i<text.length) if (text[i++]===ch) {
        if (text[i]!==ch) break;
        i++;
      }
      out+=text.slice(start,i);
      continue;
    }
    if (ch!=="[") {out+=ch;i++;continue;}
    const end=selector(text,i);
    const name=text.slice(0,i).match(/[\p{L}\p{M}\p{N}_.\\]+$/u)?.[0]??"";
    let part=text.slice(i,end);
    const qualifier=text.slice(0,i-name.length);
    const external=qualifier.endsWith("]") || /(?:'[^']*\[[^\]]+\][^']*'|\[[^\]]+\][\p{L}\p{N}_.]*)!$/u.test(qualifier);
    if (!external && (name?folded(name)===owner:local)) {
      let deleted=false;
      part=part.replace(/\[((?:'.|[^\[\]'])*)\]/gu,(token,raw)=>{
        const row=raw.startsWith("@")?"@":"";
        if (raw.startsWith("#") || folded(raw.slice(row.length).replace(/'(.)/gu,"$1"))!==key) return token;
        if (to===null) {deleted=true;return token;}
        return "["+row+columnToken(to).slice(1);
      });
      if (deleted) {
        if (name) out=out.slice(0,-name.length);
        part="#REF!";
      }
    }
    out+=part;
    i=end;
  }
  return out;
}

const fields=new Set(["f","definedName","calculatedColumnFormula","totalsRowFormula","formula","formula1","formula2"]);
export function reviseReferences(sheet,table,from,to,read,put) {
  for (const path of sheet.zip.entries.keys()) {
    if (!/^xl\/(?:workbook|(?:worksheets|tables|charts)\/[^/]+)\.xml$/.test(path)) continue;
    const xml=read(path);
    if (!xml.includes("[")) continue;
    const edits=[];
    let locked=false;
    walk(xml,(n,p)=>{
      if (n.name==="sheetProtection") locked=true;
      if (!fields.has(n.name) || !n.text?.includes("[")) return;
      const local=path===table.path || (path===sheet.path && p?.name==="c" && contains(table.area,position(p.attrs.r)));
      const next=reviseFormula(n.text,local,table.name,from,to);
      if (next!==n.text) edits.push([n.tagEnd,xml.lastIndexOf("</",n.end-1),escapeText(next)]);
    },fields);
    if (!edits.length) continue;
    if (locked) throw Error("보호된 시트의 표 참조를 변경할 수 없습니다.");
    put(path,replace(xml,edits));
  }
}
