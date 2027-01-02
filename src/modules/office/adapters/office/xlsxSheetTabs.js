import {SaxesParser} from "saxes";
import {attributes} from "./xlsxDimensions.js";
import {strToU8,zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {walk,openSheet} from "./xlsxRangeParts.js";
import {rectangle,editSteps} from "./xlsxRangeEdit.js";

const key=name=>name.normalize("NFC").toUpperCase();
export function sheetNameError(name,names,original) {
  if (!name.trim()) return "시트 이름을 입력하세요.";
  if (name.length>31) return "시트 이름은 31자까지 가능합니다.";
  if (/[\x00-\x1f\x7f\\/?*:[\]\ufffe\uffff]|^'|'$|[\ud800-\udfff]/u.test(name))
    return "시트 이름에 / \\ ? * : [ ] 또는 양 끝의 작은따옴표를 사용할 수 없습니다.";
  if (key(name)==="HISTORY") return "History는 예약된 이름입니다.";
  if (names.some(n=>n!==original && key(n)===key(name))) return "이미 사용 중인 시트 이름입니다.";
  return "";
}

export function copyName(name,names) {
  const base=name.replace(/ \(\d+\)$/,"")||name;
  const taken=new Set(names.map(key));
  for (let i=2;;i++) {
    const suffix=" ("+i+")";
    const head=base.slice(0,31-suffix.length).replace(/[\ud800-\udbff]$/,"");
    const candidate=head+suffix;
    if (!taken.has(key(candidate))) return candidate;
  }
}

export function workbookTabs(bytes,readGroup=false) {
  const zip=readZipEntries(bytes);
  const sheets=[];
  let active=0,locked=false;
  const xml=new TextDecoder("utf-8",{fatal:true}).decode(zip.readEntryBytes("xl/workbook.xml"));
  walk(xml,(n,p)=>{
    if (p?.name==="sheets" && n.name==="sheet") {
      const state=n.attrs.state??"visible";
      sheets.push({name:n.attrs.name,rel:n.attrs.rel,state,index:sheets.length});
    }
    if (n.name==="workbookView" && p?.name==="bookViews" && n.attrs.activeTab) active=Number(n.attrs.activeTab);
    if (n.name==="workbookProtection" && ["1","true"].includes(n.attrs.lockStructure)) locked=true;
  });
  const visible=sheets.filter(s=>s.state==="visible");
  if (!visible.length) throw Error("표시할 시트가 없습니다.");
  if (sheets[active]?.state!=="visible") active=visible[0].index;
  const selected=[];
  if (readGroup) {
    for (const {name,path} of viewPaths(zip,visible)) {
      const xml=new TextDecoder().decode(zip.readEntryBytes(path));
      if (xml.includes("tabSelected") && sheetView(xml).view?.selected) selected.push(name);
    }
  }
  const group=selected.length>1 && selected.includes(sheets[active].name)?selected:[];
  return {sheets,visible,active,locked,group};
}

export function selectTabs(visible,active,group,target,extend) {
  const a=visible.indexOf(active),b=visible.indexOf(target);
  if (a<0 || b<0) throw Error("보이는 시트만 선택하세요.");
  if (extend) return visible.slice(Math.min(a,b),Math.max(a,b)+1);
  const next=new Set(group);
  if (next.has(target)) next.delete(target);
  else next.add(target);
  next.add(active);
  return visible.filter(name=>next.has(name));
}

export function groupSteps(sheets,group,range,input,separators,date1904) {
  const rect=rectangle(range);
  if (group.length<2 || new Set(group).size!==group.length) throw Error("서로 다른 시트를 두 개 이상 선택하세요.");
  if (rect.count*group.length>4096 || input.length*rect.count*group.length>1000000)
    throw Error("그룹 전체 4,096셀까지 입력할 수 있습니다. 범위나 내용을 줄이세요.");
  return group.flatMap(name=>{
    const sheet=sheets.find(s=>s.name===name);
    if (!sheet?.editable || sheet.visibility!=="visible" || (sheet.kind && sheet.kind!=="worksheet"))
      throw Error("숨김 또는 보호된 시트가 있어 그룹을 편집할 수 없습니다.");
    return editSteps(sheet.sheetId,rect,"fill",input,separators,date1904);
  });
}

// A worksheet with a relationship graph cannot safely share its dependent
// parts with a copy. Preserve the original instead of dropping those parts.
function duplicatePart(bytes,source,destination) {
  const {zip,path}=openSheet(bytes,destination);
  const {xml,rels}=openSheet(bytes,source);
  if (zip.entries.has(rels) || /<(?:\w+:)?(?:drawing|tableParts|legacyDrawing|extLst|pivotTableParts)\b/.test(xml))
    throw Error("링크, 그림, 표 또는 확장 정보가 있는 시트는 복제할 수 없습니다.");
  walk(new TextDecoder().decode(zip.readEntryBytes("xl/workbook.xml")),n=>{
    if (n.name==="definedName" && n.attrs.localSheetId!==undefined)
      throw Error("시트 범위 이름이 있는 문서의 복제는 지원하지 않습니다.");
  });
  const copy=xml.replace(/<sheetView\b[^>]*>/g,tag=>tag.replace(/\s+tabSelected="[^"]*"/,""));
  const parts=Object.create(null);
  for (const part of zip.entries.keys()) parts[part]=part===path?strToU8(copy):zip.readEntryBytes(part);
  return zipSync(parts,{level:6});
}

export function assertHiddenSheets(before,bytes) {
  const hidden=before.sheets.filter(s=>s.state!=="visible");
  if (!hidden.length) return bytes;
  const after=workbookTabs(bytes);
  for (const sheet of hidden) {
    if (!after.sheets.some(s=>s.name===sheet.name && s.state===sheet.state))
      throw Error("숨김 시트 상태가 변경되어 저장을 중단했습니다.");
  }
  return bytes;
}

export async function editTab(bytes,{action,name,value}) {
  const before=workbookTabs(bytes);
  const {visible,sheets,locked}=before;
  const source=visible.find(s=>s.name===name);
  if (!source || locked) throw Error("표시된 시트와 통합 문서 보호 상태를 확인하세요.");
  const names=sheets.map(s=>s.name);
  let op,active=sheets[before.active].name;
  const index=source.index;
  switch (action) {
    case "rename": {
      const error=sheetNameError(value,names,name);
      if (error) throw Error(error);
      if (value===name) throw Error("새 이름을 입력하세요.");
      op={type:"renameSheet",sheet:index,name:value};
      names[index]=value;
      if (active===name) active=value;
      break;
    }
    case "delete":
      if (visible.length<=1) throw Error("마지막 가시 시트는 삭제할 수 없습니다.");
      if (active===name) active=(visible.find(s=>s.index>index)??visible.at(-2)).name;
      op={type:"removeSheet",index};
      names.splice(index,1);
      break;
    case "duplicate":
    case "insert": {
      const next=action==="duplicate"?copyName(name,names):value;
      const error=sheetNameError(next,names);
      if (error) throw Error(error);
      op={type:"addSheet",index:names.length,name:next};
      names.push(next);
      active=next;
      break;
    }
    case "left":
    case "right": {
      const to=visible[visible.indexOf(source)+(action==="left"?-1:1)];
      if (!to) throw Error("더 이상 이동할 수 없습니다.");
      op={type:"moveSheet",from:index,to:to.index};
      names.splice(index,1);
      names.splice(to.index,0,name);
      break;
    }
    default: throw Error("시트 명령을 확인하세요.");
  }
  const {initWasm,openWorkbook}=await import("@betteroffice/xlsx");
  await initWasm();
  const book=openWorkbook(bytes);
  let result;
  try {
    if (!book.applyOps([op]).applied) throw Error("시트 변경을 적용할 수 없습니다.");
    book.setActiveSheet(names.indexOf(active));
    if (action==="delete" || action==="rename") {
      const status=book.recalculate();
      if (status.budgetExhausted || status.limitedCells.length || status.unevaluatedCells?.length)
        throw Error("재계산할 수 없는 시트 참조가 있습니다.");
    }
    result=book.save();
  } finally {book.dispose();}
  if (action==="duplicate") result=duplicatePart(result,name,active);
  const after=workbookTabs(result);
  if (after.sheets.length!==names.length || after.sheets.some((s,i)=>s.name!==names[i]) ||
      after.sheets[after.active].name!==active) throw Error("시트 순서 또는 활성 상태를 유지할 수 없습니다.");
  return assertHiddenSheets(before,saveGroup(result,[]));
}

// Only the first workbook window is managed here. Stop parsing before
// sheetData, keeping other views, pane selections and cell XML intact.
function sheetView(xml) {
  const parser=new SaxesParser({xmlns:true});
  let depth=0,views,view,insert;
  const done={};
  parser.on("opentag",tag=>{
    depth++;
    const end=parser.position,start=xml.lastIndexOf("<",end-1);
    const prefix=tag.prefix?tag.prefix+":":"";
    if (depth===2 && tag.local==="sheetViews") views={start,end,prefix};
    else if (depth===2 && !["sheetPr","dimension"].includes(tag.local)) {
      insert={start,prefix};
      throw done;
    } else if (depth===3 && tag.local==="sheetView" && views &&
        (tag.attributes.workbookViewId?.value??"0")==="0") {
      view={start,end,selected:["true","1"].includes(tag.attributes.tabSelected?.value)};
      throw done;
    }
  });
  parser.on("closetag",()=>depth--);
  try {parser.write(xml).close();} catch(e) {if(e!==done) throw e;}
  return {view,views,insert};
}

function viewPaths(zip,sheets) {
  const paths=new Map();
  const rels="xl/_rels/workbook.xml.rels";
  walk(new TextDecoder().decode(zip.readEntryBytes(rels)),({name,attrs})=>{
    if (name==="Relationship" && attrs.Type?.endsWith("/worksheet") && attrs.TargetMode!=="External")
      paths.set(attrs.Id,resolveRelTarget(rels,attrs.Target));
  });
  return sheets.map(s=>({...s,path:paths.get(s.rel)})).filter(s=>s.path);
}

function setSelected(xml,selected) {
  const {view,views,insert}=sheetView(xml);
  if (!!view?.selected===selected) return xml;
  if (view) {
    const tag=attributes(xml.slice(view.start,view.end),{tabSelected:selected?1:null});
    return xml.slice(0,view.start)+tag+xml.slice(view.end);
  }
  if (views || !insert) throw Error("여러 창의 시트 선택을 변경할 수 없습니다.");
  const {start,prefix:p}=insert;
  return xml.slice(0,start)+"<"+p+"sheetViews><"+p+'sheetView workbookViewId="0" tabSelected="1"/></'+p+"sheetViews>"+xml.slice(start);
}

export function saveGroup(bytes,group) {
  const {sheets,active,visible}=workbookTabs(bytes);
  const targets=new Set(group.length?group:[sheets[active].name]);
  if (!targets.has(sheets[active].name) || [...targets].some(name=>!visible.some(s=>s.name===name)))
    throw Error("그룹과 활성 시트가 변경되었습니다. 다시 선택하세요.");
  const zip=readZipEntries(bytes);
  const edits=new Map();
  for (const {name,path} of viewPaths(zip,visible)) {
    const xml=new TextDecoder("utf-8",{fatal:true,ignoreBOM:true}).decode(zip.readEntryBytes(path));
    const next=setSelected(xml,targets.has(name));
    if (next!==xml) edits.set(path,strToU8(next));
    targets.delete(name);
  }
  if (targets.size) throw Error("일반 워크시트만 그룹으로 저장할 수 있습니다.");
  if (!edits.size) return bytes;
  const parts=Object.create(null);
  for (const part of zip.entries.keys()) parts[part]=edits.get(part)??zip.readEntryBytes(part);
  return zipSync(parts,{level:6});
}
