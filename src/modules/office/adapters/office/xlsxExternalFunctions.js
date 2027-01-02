import {SaxesParser} from "saxes";
import {readZipEntries} from "./ooxmlPackage.js";

const external=new Set([
  "CUBEMEMBER","CUBEVALUE","CUBESET","CUBESETCOUNT","CUBERANKEDMEMBER",
  "CUBEMEMBERPROPERTY","CUBEKPIMEMBER","RTD","WEBSERVICE","FILTERXML",
  "STOCKHISTORY","IMAGE","TRANSLATE","GETPIVOTDATA","FIELDVALUE",
]);

// Match calls, not text, quoted sheet names or structured column names.
export function externalCalls(formula) {
  const names=new Set();
  const tokens=/"(?:""|[^"])*(?:"|$)|'(?:''|[^'])*(?:'|$)|\[[^\]]*(?:\]|$)|[\p{L}\p{N}_.\\]+/gu;
  for (const match of formula.matchAll(tokens)) {
    const token=match[0];
    if (/^["'\[]/.test(token)) continue;
    let end=match.index+token.length;
    while (end<formula.length&&/\s/.test(formula[end])) end++;
    if (formula[end]!=="(") continue;
    const name=token.toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.|_XLL\.)+/,"");
    if (external.has(name)) names.add(name);
  }
  return [...names];
}

const relevant=/^xl\/(?:workbook|(?:worksheets|tables)\/[^/]+)\.xml$/i;
const possible=/CUBE|RTD|WEBSERVICE|FILTERXML|STOCKHISTORY|IMAGE|TRANSLATE|GETPIVOTDATA|FIELDVALUE|&#|<!\[CDATA\[|<!--/i;
const formulaTags=new Set(["f","definedName","calculatedColumnFormula","totalsRowFormula"]);
const local=name=>name.slice(name.lastIndexOf(":")+1);

// Compare decoded XML text, including the original spelling and prefixes.
// Shared followers carry only an index, so retain them with their master.
function scanPart(index,path,xml) {
  if (!possible.test(xml)) return;
  const shared=new Set(),pending=[];
  const parser=new SaxesParser();
  let row=0,column=0,cell,field,tableColumn;
  parser.on("opentag",tag=>{
    const name=local(tag.name),a=tag.attributes;
    if (name==="row") {row=a.r||Number(row)+1;column=0;}
    if (name==="tableColumn") tableColumn=a.id;
    if (name==="c") {
      column++;
      cell={key:a.r||[row,column],type:a.t||"n"};
    }
    if (formulaTags.has(name)||name==="v"&&cell)
      field={name,attrs:a,text:""};
  });
  const append=text=>{if (field) field.text+=text;};
  parser.on("text",append);
  parser.on("cdata",append);
  function record(info) {
    const names=externalCalls(info.formula);
    if (names.length) {
      for (const name of names) index.names.add(name);
      if (info.shared!==undefined) shared.add(info.shared);
      index.records.push(JSON.stringify([path,info]));
    } else if (info.shared!==undefined) pending.push(info);
  }
  parser.on("closetag",tag=>{
    const name=local(tag.name);
    if (field?.name===name) {
      const {attrs,text}=field;
      if (name==="v") cell.value=text;
      else if (name==="f"&&cell) {
        cell.formula=text;
        if (attrs.t==="shared") cell.shared=attrs.si;
        if (attrs.ref) cell.ref=attrs.ref;
        if (attrs.t&&attrs.t!=="normal") cell.kind=attrs.t;
      } else record({key:[name,attrs.name,attrs.localSheetId,tableColumn],formula:text});
      field=undefined;
    }
    if (name==="c"&&cell) {
      if (cell.formula!==undefined&&(cell.shared!==undefined||possible.test(cell.formula))) record(cell);
      cell=undefined;
    }
  });
  parser.write(xml).close();
  for (const info of pending) if (shared.has(info.shared)) index.records.push(JSON.stringify([path,info]));
}

export function externalIndex(report) {
  const index={names:new Set(),records:[]};
  for (const path of report.partNames) {
    if (relevant.test(path)) scanPart(index,path,report.readPartText(path));
  }
  index.records.sort();
  return index;
}

export function readExternalIndex(bytes) {
  const zip=readZipEntries(bytes),decoder=new TextDecoder("utf-8",{fatal:true});
  return externalIndex({partNames:zip.entries.keys(),readPartText:path=>decoder.decode(zip.readEntryBytes(path))});
}

export function externalChanged(before,after) {
  return before.records.length!==after.records.length||before.records.some((v,i)=>v!==after.records[i]);
}

export function assertExternalPreserved(original,bytes) {
  if (externalChanged(original,readExternalIndex(bytes)))
    throw Error("외부 데이터 수식이나 저장된 결과가 바뀌어 작업을 중단했습니다. 변경을 취소한 뒤 다시 시도하세요.");
  return bytes;
}
