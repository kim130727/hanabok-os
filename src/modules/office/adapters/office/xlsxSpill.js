import {strToU8,zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {walk,openSheet,assertWritable} from "./xlsxRangeParts.js";
import {rectangle,position} from "./xlsxRangeEdit.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {arrayMetadata} from "./xlsxFormulaOptions.js";
import {mapReferences,spillReference} from "./xlsxSpillReferences.js";

const links="xl/_rels/workbook.xml.rels";
const decoder=new TextDecoder("utf-8",{fatal:true});
const text=(zip,path)=>decoder.decode(zip.readEntryBytes(path));
const intersects=(a,b)=>a.left<=b.right && b.left<=a.right && a.top<=b.bottom && b.top<=a.bottom;
const inside=(a,{row,col})=>a && row>=a.top && row<=a.bottom && col>=a.left && col<=a.right;
const sequence=/^=(?:_xlfn\.)?SEQUENCE\(/i;
const key=({row,col})=>columnName(col+1)+(row+1);

function arrays(xml,dynamic) {
  const result=[];
  if (!/\bt\s*=\s*["']array["']/.test(xml)) return result;
  walk(xml,(f,c)=>{
    if (f.name!=="f" || c?.name!=="c" || f.attrs.t!=="array") return;
    const rect=rectangle(f.attrs.ref??c.attrs.r);
    if (key({row:rect.top,col:rect.left})!==c.attrs.r) throw Error("배열의 첫 셀 주소를 확인하세요.");
    result.push({...rect,address:c.attrs.r,dynamic:dynamic && c.attrs.cm==="1"});
  });
  return result;
}

export function spillIndex(bytes) {
  const zip=readZipEntries(bytes),paths=new Map(),index=[];
  const dynamic=zip.entries.has("xl/metadata.xml") && arrayMetadata(zip,new Map());
  walk(text(zip,links),n=>{
    const a=n.attrs;
    if (n.name==="Relationship" && a.Type?.endsWith("/worksheet") && a.TargetMode!=="External")
      paths.set(a.Id,resolveRelTarget(links,a.Target));
  });
  walk(text(zip,"xl/workbook.xml"),(n,p)=>{
    if (n.name!=="sheet" || p?.name!=="sheets") return;
    const path=paths.get(n.attrs.rel);
    index.push({name:n.attrs.name,path,arrays:path?arrays(text(zip,path),dynamic):[]});
  });
  return index;
}

function targetRange(point,input) {
  const args=input.replace(sequence,"").replace(/\)$/,"").split(",").map(s=>s.trim());
  if (!input.endsWith(")") || args.length>4 || !/^\d+$/.test(args[0]) ||
      (args.length>1 && !/^\d+$/.test(args[1])) ||
      args.slice(2).some(a=>!/^([+-]?(?:\d+\.?\d*|\.\d+)|\$?[A-Z]{1,3}\$?[1-9]\d{0,6})$/i.test(a)))
    throw Error("SEQUENCE의 행·열은 양의 정수, 시작값과 간격은 숫자 또는 셀 주소로 입력하세요.");
  const rows=Number(args[0]),cols=Number(args[1]??1);
  if (rows<1 || cols<1 || rows*cols>4096) throw Error("스필 범위는 1~4,096셀까지 지원합니다.");
  const end={row:point.row+rows-1,col:point.col+cols-1};
  if (end.row>=1048576 || end.col>=16384) throw Error("스필 범위가 워크시트 경계를 벗어납니다.");
  return rectangle(key(point)+":"+key(end));
}

export function containsArray(list,{anchor,focus}) {
  const selection=rectangle(key(anchor)+":"+key(focus));
  return list.some(a=>intersects(a,selection));
}

export function spillDecision(list,point,input) {
  const previous=list.find(r=>inside(r,point));
  if (previous && !previous.dynamic) return {action:"refuse",message:"레거시 배열 범위는 고정되어 일부 셀을 편집할 수 없습니다."};
  if (previous && previous.address!==key(point)) return {action:"refuse",message:"스필 결과 셀입니다. "+previous.address+"에서 수정하세요."};
  try {
    if (sequence.test(input)) {
      targetRange(point,input);
      return {action:"spill"};
    }
    if (previous) return input===""?{action:"spill"}:{action:"refuse",message:"앵커에 SEQUENCE를 입력하거나 먼저 수식을 지우세요."};
    const replacement=spillReference(input,key(point),list);
    if (replacement) return {action:"replace",input:replacement};
  } catch (error) {return {action:"refuse",message:error.message};}
}

export function guardSpill(list,point,input) {
  const decision=spillDecision(list,point,input);
  return decision?.action==="spill"?{action:"refuse",message:"스필 수식은 입력 후 Enter로 적용하세요."}:decision;
}

function checkSpace(sheet,previous,next) {
  const {xml,read,rels,zip}=sheet;
  if (next && zip.entries.has(rels)) walk(read(rels),n=>{
    if (n.name!=="Relationship" || !n.attrs.Type?.endsWith("/table")) return;
    if (n.attrs.TargetMode==="External") throw Error("표의 범위를 확인할 수 없습니다.");
    walk(read(resolveRelTarget(rels,n.attrs.Target)),table=>{
      if (table.name==="table" && intersects(next,rectangle(table.attrs.ref)))
        throw Error("표 내부에는 스필 범위를 만들 수 없습니다. "+table.attrs.ref);
    });
  });
  walk(xml,(n,p)=>{
    assertWritable(n,p);
    if (previous && n.name==="f" && p?.name==="c" && p.attrs.r!==previous.address && inside(previous,position(p.attrs.r)))
      throw Error("스필 범위에 다른 수식이 있습니다. "+p.attrs.r);
    if (!next) return;
    if (n.name==="mergeCell" && intersects(next,rectangle(n.attrs.ref)))
      throw Error("병합 셀과 스필 범위가 겹칩니다. "+n.attrs.ref);
    if (p?.name==="c" && ["v","f","is"].includes(n.name)) p.used=true;
    if (n.name==="c" && p?.name==="row" && n.used) {
      const point=position(n.attrs.r);
      if (inside(next,point) && !inside(previous,point) && key(point)!==key({row:next.top,col:next.left}))
        throw Error("스필 범위에 값이 있습니다. "+n.attrs.r);
      if (inside(next,point) && n.attrs.cm && !inside(previous,point))
        throw Error("다른 셀 메타데이터를 덮어쓸 수 없습니다.");
    }
  });
}

function pack(zip,changes) {
  const parts=Object.create(null);
  for (const path of zip.entries.keys()) if (!changes.has(path)) parts[path]=zip.readEntryBytes(path);
  for (const [path,data] of changes) parts[path]=data;
  return zipSync(parts,{level:6});
}

// The engine may drop cm when serializing a changed anchor. Restore only
// known dynamic cells, never upgrade a neighbouring legacy array.
function mark(xml,expected,seed) {
  const edits=[],missing=new Map(expected.map(a=>[a.address,a]));
  walk(xml,(f,c)=>{
    if (f.name!=="f" || c?.name!=="c" || !missing.has(c.attrs.r)) return;
    const a=missing.get(c.attrs.r);
    if (c.attrs.cm && c.attrs.cm!=="1") throw Error("배열 메타데이터를 확인하세요.");
    if (c.attrs.r===seed) {
      if (!/^(?:_xlfn\.)?SEQUENCE\(/i.test(f.text)) throw Error("SEQUENCE 결과를 확인할 수 없습니다.");
      edits.push([f,attributes(xml.slice(f.start,f.tagEnd),{t:"array",ref:a.a1})]);
    } else if (f.attrs.t!=="array" || rectangle(f.attrs.ref??c.attrs.r).a1!==a.a1)
      throw Error("스필 범위가 변경되어 저장할 수 없습니다. "+a.address);
    if (!c.attrs.cm) edits.push([c,attributes(xml.slice(c.start,c.tagEnd),{cm:1})]);
    missing.delete(a.address);
  });
  if (missing.size) throw Error("스필 앵커가 누락되었습니다.");
  let at=0;
  const chunks=[];
  for (const [n,tag] of edits.sort(([a],[b])=>a.start-b.start)) {
    chunks.push(xml.slice(at,n.start),tag);
    at=n.tagEnd;
  }
  return chunks.join("")+xml.slice(at);
}

export function preserveSpills(bytes,index,edit) {
  const targets=index.filter(s=>s.arrays.some(a=>a.dynamic) || edit?.path===s.path);
  if (!targets.length) return bytes;
  const zip=readZipEntries(bytes),changes=new Map();
  if (!arrayMetadata(zip,changes)) throw Error("기존 배열 메타데이터를 보존할 수 없습니다.");
  for (const {path,arrays} of targets) {
    const input=text(zip,path);
    const update=edit?.path===path?edit:undefined;
    const dynamic=arrays.filter(a=>a.dynamic);
    const expected=dynamic.filter(a=>a.address!==update?.address);
    if (update?.next) expected.push({...update.next,address:update.address});
    let output=mark(input,expected,update?.seed?update.address:undefined);
    if (update?.seed) output=mapReferences(output,true,new Map(dynamic.map(a=>[a.address,a.a1])));
    if (output!==input) changes.set(path,strToU8(output));
  }
  return changes.size?pack(zip,changes):bytes;
}

export async function editSpill(bytes,name,{point,input}) {
  const index=spillIndex(bytes),sheet=openSheet(bytes,name);
  const i=index.findIndex(s=>s.name===name);
  const list=index[i].arrays,previous=list.find(r=>inside(r,point));
  const decision=spillDecision(list,point,input);
  if (decision?.action!=="spill") throw Error(decision?.message??"스필 수식을 확인하세요.");
  const next=input?targetRange(point,input):null;
  if (previous?.count>4096) throw Error("4,096셀을 넘는 배열은 편집할 수 없습니다.");
  if (list.some(r=>r!==previous && ((next && intersects(next,r)) || (previous && intersects(previous,r)))))
    throw Error("다른 배열과 겹칩니다.");
  checkSpace(sheet,previous,next);
  const edit={path:sheet.path,address:key(point),next};
  const {initWasm,openWorkbook}=await import("@betteroffice/xlsx");
  await initWasm();
  const book=openWorkbook(bytes);
  let prepared;
  try {
    const write=(row,col,value)=>{
      if (!book.editCell(i,row,col,value).applied) throw Error("스필 범위를 수정할 수 없습니다.");
    };
    const expression=input.replace(/^(=(?:_xlfn\.)?SEQUENCE\(\s*\d+\s*)\)$/i,"$1,1)");
    write(point.row,point.col,expression);
    // Deleting the formula alone can leave ordinary numeric cells behind.
    if (!next && previous) {
      for (let r=previous.top;r<=previous.bottom;r++) for (let c=previous.left;c<=previous.right;c++)
        if (r!==point.row || c!==point.col) write(r,c,"");
    }
    prepared=preserveSpills(book.save(),index,{...edit,seed:true});
  } finally {book.dispose();}
  const calc=openWorkbook(prepared);
  try {
    const state=calc.recalculate();
    if (state.budgetExhausted || state.limitedCells.length || state.unevaluatedCells?.length)
      throw Error("스필 결과를 계산할 수 없습니다.");
    return preserveSpills(calc.save(),index,edit);
  } finally {calc.dispose();}
}

export {originalSpill} from "./xlsxSpillReferences.js";
