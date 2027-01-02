import {calculationPolicy,calculateWorkbook} from "./xlsxCalculation.js";
import {SaxesParser} from "saxes";
import {readZipEntries} from "./ooxmlPackage.js";
import {externalCalls} from "./xlsxExternalFunctions.js";
import {position} from "./xlsxRangeEdit.js";
import {columnName} from "./xlsxDimensions.js";

const key=name=>name.toUpperCase();
const identity=item=>JSON.stringify([item.scope,key(item.name)]);
const same=(a,b)=>a.scope===b.scope && key(a.name)===key(b.name);
const reserved=/^_(?:xlnm|xlfn|xlpm|xlws|xll)\./i;
const literal=/"(?:""|[^"])*"/g;
const address=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i;
const invalidRef=/#(?:REF!|NAME\?|VALUE!|NUM!|DIV\/0!|NULL!|N\/A\b)/i;
function isExternal(expr) {
  return /\[|\]|[|]|(?:^|\W)(?:DDE|CALL|EXEC|REGISTER(?:\.ID)?)\s*\(/i.test(expr.replace(literal,"")) ||
    externalCalls(expr).length>0;
}

export function identifierError(name) {
  if (!name || name.length>255) return "이름은 1~255자로 입력하세요.";
  if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.]*$/u.test(name))
    return "첫 글자는 문자, 밑줄 또는 역슬래시여야 합니다. 공백과 특수 문자는 사용할 수 없습니다.";
  if (reserved.test(name) || /^(?:[RC]|R\d*C\d*|TRUE|FALSE)$/i.test(name))
    return "예약어 또는 R1C1 주소는 이름으로 사용할 수 없습니다.";
  if (address.test(name)) {
    try {position(name.toUpperCase());return "셀 주소는 이름으로 사용할 수 없습니다.";}
    catch { /* Outside the Excel grid, e.g. XFE1, is a valid identifier. */ }
  }
  return "";
}

// Read the original XML as well as the engine data: comments and opaque
// workbook links are not exposed by listDefinedNames().
export function nameIndex(bytes) {
  const zip=readZipEntries(bytes);
  const read=path=>new TextDecoder("utf-8",{fatal:true}).decode(zip.readEntryBytes(path));
  const sheets=[],items=[],links=[];
  const parser=new SaxesParser({xmlns:true});
  let current,locked=false;
  parser.on("opentag",tag=>{
    const get=k=>tag.attributes[k]?.value;
    if (tag.local==="sheet") sheets.push({name:get("name"),visible:!get("state") || get("state")==="visible"});
    if (tag.local==="workbookProtection" && ["1","true"].includes(get("lockStructure"))) locked=true;
    if (tag.local==="externalReference") links.push(Object.values(tag.attributes).find(a=>a.local==="id")?.value);
    if (tag.local==="definedName") {
      const raw=get("localSheetId");
      current={name:get("name")??"",scope:raw===undefined?null:Number(raw),refersTo:"",
        hidden:["1","true"].includes(get("hidden")),comment:get("comment")??""};
    }
  });
  const text=value=>{if (current) current.refersTo+=value;};
  parser.on("text",text);
  parser.on("cdata",text);
  parser.on("closetag",tag=>{
    if (current && tag.local==="definedName") {items.push(current);current=null;}
  });
  parser.write(read("xl/workbook.xml")).close();
  const counts=new Map();
  for (const item of items) {
    const id=identity(item);
    counts.set(id,(counts.get(id)??0)+1);
  }
  for (const item of items) {
    const builtin=reserved.test(item.name);
    const duplicate=counts.get(identity(item))>1;
    const missing=item.scope!==null && !sheets[item.scope];
    item.external=isExternal(item.refersTo);
    item.readonly=locked || builtin || duplicate || missing || item.hidden || item.external ||
      (item.scope!==null && !sheets[item.scope]?.visible);
    item.warning=duplicate?"같은 범위에 중복 이름이 있습니다.":missing?"이름의 시트를 찾을 수 없습니다.":
      (!builtin && identifierError(item.name)) || referenceError(item.refersTo,sheets);
  }
  const relations=[];
  if (links.length) {
    const rels=new SaxesParser({xmlns:true});
    rels.on("opentag",t=>{
      if (t.local==="Relationship" && links.includes(t.attributes.Id?.value))
        relations.push([t.attributes.Id.value,t.attributes.Target?.value,t.attributes.Type?.value]);
    });
    rels.write(read("xl/_rels/workbook.xml.rels")).close();
  }
  const externalParts=[];
  for (const path of zip.entries.keys()) if (/^xl\/externalLinks\/.*\.xml(?:\.rels)?$/i.test(path))
    externalParts.push([path,read(path)]);
  return {sheets,items,locked,links:JSON.stringify([links,relations.sort(),externalParts.sort()])};
}

export function resolveName(items,name,active) {
  return items.find(n=>same(n,{name,scope:active}))??items.find(n=>same(n,{name,scope:null}));
}

export function selectionRef(sheet,range) {
  const absolute=range.split(":").map(a=>{
    const {row,col}=position(a.toUpperCase());
    return "$"+columnName(col+1)+"$"+(row+1);
  });
  return "'"+sheet.replaceAll("'","''")+"'!"+absolute.join(":");
}

function referenceError(expr,sheets) {
  const plain=expr.replace(literal,"");
  if (!expr.trim() || invalidRef.test(plain)) return "참조 오류가 있는 이름입니다.";
  if (isExternal(expr)) return "";
  for (const [,quoted,bare] of plain.matchAll(/(?:'((?:[^']|'')*)'|([\p{L}\p{N}_.]+))!/gu)) {
    const name=(quoted??bare).replaceAll("''","'");
    if (!sheets.some(s=>key(s.name)===key(name))) return "참조하는 시트를 찾을 수 없습니다.";
  }
  return "";
}

export function definitionError(index,request) {
  const {name,scope,action}=request;
  if (index.locked) return "통합 문서 구조가 보호되어 있습니다.";
  const previous=index.items.find(n=>same(n,request));
  if (scope!==null && !index.sheets[scope]?.visible) return "보이는 시트를 선택하세요.";
  if (!["create","update","delete"].includes(action)) return "이름 작업을 선택하세요.";
  if (action==="create" && previous) return "같은 범위에 이미 등록된 이름입니다.";
  if (action!=="create" && (!previous || previous.readonly)) return "이 이름은 변경할 수 없습니다.";
  if (action==="delete") return "";
  const error=identifierError(name);
  if (error) return error;
  const expr=request.refersTo.trim().replace(/^=/,"").trim();
  if (!expr || expr.length>8192) return "참조 범위나 수식을 1~8,192자로 입력하세요.";
  if (isExternal(expr)) return "외부 참조와 구조화 참조는 읽기 전용입니다.";
  const refError=referenceError(expr,index.sheets);
  if (refError) return refError;
  if (key(expr)===key(name)) return "자기 자신을 참조할 수 없습니다.";
  if (/^[\p{L}_\\][\p{L}\p{M}\p{N}_.]*$/u.test(expr) && !address.test(expr) &&
      !/^(?:TRUE|FALSE)$/i.test(expr) && !resolveName(index.items,expr,scope))
    return "정의되지 않은 이름입니다.";
  return "";
}

// Compare the exact external link graph and name metadata. Refuse to save
// if the engine has silently discarded an opaque definition or its comment.
export function assertNamePreserved(before,bytes) {
  if (!before.items.length && before.links==="[[],[],[]]") return bytes;
  checkPreserved(before,nameIndex(bytes));
  return bytes;
}

function checkPreserved(before,after,change) {
  if (before.links!==after.links) throw Error("외부 이름 연결이 변경되어 저장하지 않았습니다.");
  const byKey=new Map(after.items.map(n=>[identity(n),n]));
  for (const item of before.items) {
    const target=change && same(item,change);
    if (target && change.action==="delete") continue;
    const match=byKey.get(identity(item));
    if (!match || item.comment!==match.comment || item.hidden!==match.hidden ||
        (!target && item.refersTo!==match.refersTo))
      throw Error("정의 이름 또는 설명을 보존할 수 없습니다. 원본을 유지합니다.");
  }
}

export async function editName(bytes,request) {
  const index=nameIndex(bytes);
  const error=definitionError(index,request);
  if (error) throw Error(error);
  const {name,scope,action}=request;
  const remove=action==="delete";
  const expression=remove?"":request.refersTo.trim().replace(/^=/,"").trim();
  if (!remove && index.items.some(n=>same(n,request) && expression===n.refersTo))
    throw Error("바꿀 참조 범위나 수식을 입력하세요.");
  const {initWasm,openWorkbook}=await import("@betteroffice/xlsx");
  await initWasm();
  const policy=calculationPolicy(bytes);
  let saved;
  const book=openWorkbook(bytes);
  try {
    const op=remove?{type:"deleteDefinedName",name,scope}:
      {type:"setDefinedName",name,scope,refers_to:expression};
    let result;
    try {result=book.applyOps([op]);}
    catch {throw Error("이름 또는 참조 수식이 잘못되었습니다. 시트 이름과 괄호를 확인하세요.");}
    if (!result.applied) throw Error("정의 이름을 변경할 수 없습니다.");
    if (!policy.iterate) {
      const calc=book.recalculate();
      if (calc.budgetExhausted || calc.limitedCells.length || calc.unevaluatedCells?.length)
        throw Error("계산할 수 없는 수식이 있어 이름을 변경하지 않았습니다.");
    }
    saved=book.save();
  } finally {book.dispose();}
  if (policy.iterate) saved=await calculateWorkbook(saved,"",{...policy,scope:"all"});
  const after=nameIndex(saved);
  const changed=after.items.find(n=>same(n,request));
  if (remove?!!changed:changed?.refersTo!==expression) throw Error("정의 이름의 저장 결과가 일치하지 않습니다.");
  checkPreserved(index,after,request);
  return saved;
}
