import {strToU8,zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {walk} from "./xlsxRangeParts.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {position,rectangle} from "./xlsxRangeEdit.js";

const workbook="xl/workbook.xml";
const relations="xl/_rels/workbook.xml.rels";
const decode=new TextDecoder("utf-8",{fatal:true,ignoreBOM:true});
const text=(zip,path)=>decode.decode(zip.readEntryBytes(path));
const enabled=value=>["1","true"].includes(value);
function settings(xml) {
  let calc,root,after;
  walk(xml,(n,p)=>{
    if (!p && n.name==="workbook") root=n;
    if (p?.name!=="workbook") return;
    if (n.name==="calcPr") calc=n;
    if (["sheets","functionGroups","externalReferences","definedNames"].includes(n.name)) after=n.end;
  });
  const a=calc?.attrs??{};
  const policy={mode:a.calcMode??"auto",iterate:enabled(a.iterate),
    count:Number(a.iterateCount??100),delta:Number(a.iterateDelta??0.001)};
  function update(request,hasTable) {
    if (request.scope==="sheet") return xml;
    const patch={calcMode:request.mode,iterate:request.iterate?1:0,fullCalcOnLoad:hasTable&&request.mode==="auto"?1:0};
    if (request.iterate) Object.assign(patch,{iterateCount:request.count,iterateDelta:request.delta});
    if (calc) return xml.slice(0,calc.start)+attributes(xml.slice(calc.start,calc.tagEnd),patch)+xml.slice(calc.tagEnd);
    if (!root || !after) throw Error("통합 문서의 계산 설정 위치를 찾을 수 없습니다.");
    return xml.slice(0,after)+attributes("<"+root.prefix+"calcPr/>",patch)+xml.slice(after);
  }
  return {policy,update};
}

export function calculationPolicy(bytes) {
  return settings(text(readZipEntries(bytes),workbook)).policy;
}
export function policyError({mode,iterate,count,delta}) {
  if (!["auto","autoNoTable","manual"].includes(mode)) return "계산 방식을 선택하세요.";
  if (iterate && (!Number.isInteger(count)||count<1||count>200)) return "반복 횟수는 1~200 사이의 정수로 입력하세요.";
  if (iterate && (!Number.isFinite(delta)||delta<=0)) return "변화 한도는 0보다 큰 수로 입력하세요.";
  return "";
}

function worksheets(zip,xml) {
  const paths=new Map(),sheets=[];
  walk(text(zip,relations),({name,attrs:a})=>{
    if (name==="Relationship" && a.Type?.endsWith("/worksheet") && a.TargetMode!=="External")
      paths.set(a.Id,resolveRelTarget(relations,a.Target));
  });
  walk(xml,(node,parent)=>{
    if (node.name!=="sheet" || parent?.name!=="sheets") return;
    const path=paths.get(node.attrs.rel);
    if (!path || !zip.entries.has(path)) throw Error("시트 연결을 확인할 수 없습니다.");
    sheets.push({name:node.attrs.name,path});
  });
  return sheets;
}

// The array anchor owns every cached member. Accept only complete, fixed
// SEQUENCE rectangles. Never create spill cells or change their metadata.
function markArray(address,f,members) {
  const dims=/^(?:_xlfn\.)?SEQUENCE\(\s*(\d+)\s*,\s*(\d+)\s*[,)]/i.exec(f.text??"");
  const rect=rectangle(f.attrs.ref??"");
  if (!dims || rect.rows!==Number(dims[1]) || rect.cols!==Number(dims[2]) ||
      rect.count>4096 || columnName(rect.left+1)+(rect.top+1)!==address)
    throw Error("고정 크기 SEQUENCE 배열의 범위를 확인하세요. "+address);
  for (let row=rect.top;row<=rect.bottom;row++) {
    for (let col=rect.left;col<=rect.right;col++) {
      const a=columnName(col+1)+(row+1);
      if (members.has(a)) throw Error("배열 범위가 겹칩니다. "+a);
      members.set(a,rect.a1);
    }
  }
}

function formulas(xml,selected=true) {
  const cells=new Map(),members=new Map();
  if (!/<(?:[\w.-]+:)?f[\s/>]/.test(xml)) return cells;
  walk(xml,(node,parent)=>{
    if (parent?.name==="c" && node.name==="f") parent.formula=node;
    if (parent?.name==="c" && node.name==="v") parent.cache=node;
    if (node.name!=="c" || parent?.name!=="row") return;
    const address=node.attrs.r;
    if (selected && node.formula?.attrs.t==="array") markArray(address,node.formula,members);
    node.array=members.get(address);
    if (node.array && node.formula?.attrs.t!=="array" &&
        (node.formula || !node.cache || ![undefined,"n","e"].includes(node.attrs.t)))
      throw Error("배열 결과 셀을 확인하세요. "+address);
    if (!node.formula && !node.array) return;
    if (!address || cells.has(address)) throw Error("수식 셀 주소가 잘못되었습니다.");
    cells.set(address,node);
  });
  for (const address of members.keys())
    if (!cells.has(address)) throw Error("배열 결과가 누락되었습니다. "+address);
  return cells;
}

function patchXml(xml,edits) {
  const chunks=[];
  let at=0;
  for (const [start,end,value] of edits) {
    if (start<at) throw Error("계산할 셀 범위가 겹칩니다.");
    chunks.push(xml.slice(at,start),value);
    at=end;
  }
  return chunks.join("")+xml.slice(at);
}
function pack(zip,parts) {
  const all=Object.create(null);
  for (const path of zip.entries.keys()) all[path]=parts.has(path)?strToU8(parts.get(path)):zip.readEntryBytes(path);
  return zipSync(all,{level:6});
}

// Only simple numeric, same-sheet self references are candidates. WASM
// evaluates the arithmetic. No formula source is executed as JavaScript.
function iteration(address,formula,index) {
  if (!/^[0-9A-Z$.\s()+*/^%-]+$/i.test(formula) || formula.length>512) return;
  const refs=/(?<![A-Z0-9_.])\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?![A-Z0-9_.(])/gi;
  const same=ref=>ref.replaceAll("$","").toUpperCase()===address;
  if (!formula.match(refs)?.some(same)) return;
  if (/[A-Z$]/i.test(formula.replace(refs,"0").replace(/(\d)E[+-]?\d+/gi,"$1")))
    throw Error("반복 계산은 같은 시트의 직접 참조와 숫자 산술식만 지원합니다.");
  return {index,address,...position(address),value:0,
    input:value=>"="+formula.replace(refs,ref=>same(ref)?"("+value+")":ref)};
}

function converge(book,cycles,{count,delta}) {
  if (!cycles.length) return;
  if (cycles.length>32) throw Error("반복 계산 셀은 32개까지 지원합니다.");
  const sheets=book.readCells({ranges:[]}).sheets;
  for (let step=0;step<count;step++) {
    for (const c of cycles) book.editCell(c.index,c.row,c.col,c.input(c.value));
    let done=true;
    for (const c of cycles) {
      const range={sheetId:sheets[c.index].sheetId,range:{kind:"a1",a1:c.address}};
      const cell=book.readCells({ranges:[range]}).ranges[0].cells[0][0];
      if (cell.value.kind!=="number" || !Number.isFinite(cell.value.value))
        throw Error("반복 계산 결과가 숫자가 아닙니다. "+c.address);
      if (Math.abs(cell.value.value-c.value)>delta) done=false;
      c.value=cell.value.value;
    }
    if (done) return;
  }
  throw Error("설정한 횟수 안에 수렴하지 않았습니다. 원본을 유지합니다.");
}

// Keep the original cell, formula, style and extensions. Adopt just the
// recalculated value and its Excel type, even for temporary iteration inputs.
function merge(xml,cells,output) {
  const results=formulas(output),edits=[];
  for (const [address,cell] of cells) {
    const result=results.get(address);
    if (!result?.cache || result.array!==cell.array || !["n","str","e","b",undefined].includes(result.attrs.t))
      throw Error("계산 결과를 확인할 수 없습니다. "+address);
    const v=result.cache;
    const value=output.slice(v.tagEnd,v.end).replace(/<\/(?:[\w.-]+:)?v>$/,"");
    const prefix=cell.prefix;
    const cache="<"+prefix+"v>"+value+"</"+prefix+"v>";
    edits.push([cell.start,cell.tagEnd,attributes(xml.slice(cell.start,cell.tagEnd),{t:result.attrs.t??null})]);
    edits.push([cell.cache?.start??cell.formula.end,cell.cache?.end??cell.formula.end,cache]);
  }
  return patchXml(xml,edits);
}

export async function calculateWorkbook(bytes,active,request,progress) {
  const zip=readZipEntries(bytes);
  const xml=text(zip,workbook);
  const {update,policy}=settings(xml);
  const one=request.scope==="sheet";
  const options=one?policy:request;
  const error=policyError(options);
  if (error) throw Error(error);
  if (!["sheet","all","rebuild"].includes(request.scope)) throw Error("계산 범위를 선택하세요.");
  const sheets=worksheets(zip,xml);
  if (one && !sheets.some(s=>s.name===active)) throw Error("현재 시트를 찾을 수 없습니다.");
  let hasTable=false;
  const temp=new Map(),parts=new Map(),targets=[],cycles=[];
  for (const [index,{name,path}] of sheets.entries()) {
    progress?.({label:"시트 확인",done:index,total:sheets.length});
    const selected=!one || active===name;
    const original=text(zip,path),cells=formulas(original,selected),edits=[];
    for (const [address,cell] of cells) {
      const f=cell.formula;
      if (!f) continue; // Array member, merged with its anchor.
      if (f.attrs.t==="dataTable") hasTable=true;
      if (!selected || f.attrs.t==="dataTable") {
        // Freeze other sheets and What-If table anchors at their stored value.
        if (!cell.cache) throw Error("저장값이 없는 참조가 있습니다. 전체 계산을 확인하세요.");
        edits.push([f.start,f.end,""]);
        cells.delete(address);
        continue;
      }
      if (f.attrs.t && f.attrs.t!=="normal" && !cell.array) throw Error("지원하지 않는 수식 형식입니다. "+address);
      if (f.text) {
        const cycle=iteration(address,f.text,index);
        if (cycle && !options.iterate) throw Error("순환 참조가 있습니다. 반복 계산을 사용하세요. "+address);
        if (cycle) cycles.push(cycle);
      }
      if (request.scope==="rebuild" && cell.cache) edits.push([cell.cache.start,cell.cache.end,""]);
    }
    if (edits.length) temp.set(path,patchXml(original,edits));
    if (cells.size) targets.push({path,original,cells});
  }
  progress?.({label:"수식 계산"});
  const {initWasm,openWorkbook}=await import("@betteroffice/xlsx");
  await initWasm();
  const book=openWorkbook(temp.size?pack(zip,temp):bytes);
  try {
    converge(book,cycles,options);
    const status=book.recalculate();
    if (status.budgetExhausted || status.limitedCells.length || status.unevaluatedCells?.length)
      throw Error("계산할 수 없는 수식이 있습니다. 순환 참조와 반복 계산 설정을 확인하세요.");
    const output=readZipEntries(book.save());
    for (const [index,{path,original,cells}] of targets.entries()) {
      parts.set(path,merge(original,cells,text(output,path)));
      progress?.({label:"계산값 반영",done:index+1,total:targets.length});
    }
  } finally {book.dispose();}
  if (!one) parts.set(workbook,update(request,hasTable));
  progress?.({label:"통합 문서 압축"});
  return pack(zip,parts);
}
