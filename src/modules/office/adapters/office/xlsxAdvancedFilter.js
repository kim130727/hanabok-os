import {strToU8} from "fflate";
import {openSheet,walk} from "./xlsxRangeParts.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {tag,replace,intersects} from "./xlsxPasteParts.js";
import {resolveRelTarget} from "./ooxmlPackage.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {scan,recalculate,saveChanges} from "./xlsxCellTransfer.js";
import {columnContext} from "./xlsxSortKeys.js";
import {dayKey} from "./xlsxDateFilter.js";
import {calendarStyles} from "./xlsxCellStyle.js";
import {calendarText,uses1904} from "./xlsxDates.js";
import {condition,filterPlan,restoredRequest} from "./xlsxFilterCriteria.js";
export {filterModes,comparisons,filterPlan} from "./xlsxFilterCriteria.js";

// Remember which rows this filter hid. A worksheet's hidden attribute alone
// cannot distinguish filtered rows from manually hidden rows on reopen.
const uri="urn:hanabok-office:xlsx:filter-rows:1";
const active=n=>["1","true"].includes(n?.attrs.hidden);

function context(sheet,area) {
  const rows=new Map(),previous=new Set(),columns=new Map();
  let root,props,data,after,filter,sort,owned=false,foreign=false;
  const {rules,read}=columnContext(sheet,(n,p)=>{
    if (!p) root=n;
    if (p?.name==="worksheet") {
      if (n.name==="sheetPr") props=n;
      if (n.name==="sheetData") data=n;
      if (["sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios"].includes(n.name)) after=n;
      if (n.name==="autoFilter") filter=n;
    }
    if (["filters","customFilters","filterColumn"].includes(p?.name)) (p.items??=[]).push(n);
    if (p?.name==="autoFilter") {
      if (n.name==="filterColumn") {
        const col=area.left+Number(n.attrs.colId);
        if (!Number.isInteger(col) || col<area.left || col>area.right || columns.has(col) || n.items?.length!==1) foreign=true;
        else columns.set(col,n.items[0]);
      }
      else if (n.name==="sortState") sort=n;
      else if (n.name!=="extLst") foreign=true;
    }
    if (p?.name==="ext" && n.uri===uri && n.name==="filtered" && p.attrs.uri===uri) {
      p.managed=true;
      p.rows=n.attrs.rows;
    }
    if (p?.name==="extLst" && n.name==="ext") {
      if (n.managed) p.rows=n.rows;
      else p.foreign=true;
    }
    if (n.name==="extLst" && p?.name==="autoFilter") {
      if (n.foreign) foreign=true;
      if (n.rows!==undefined) {
        owned=true;
        for (const id of n.rows.split(" ")) if (id) previous.add(Number(id));
      }
    }
    if (n.name==="row" && p?.name==="sheetData") rows.set(Number(n.attrs.r)-1,n);
    if (n.name==="mergeCell" && intersects(rectangle(n.attrs.ref),area)) throw Error("병합 셀을 제외하고 선택하세요.");
  });
  if (!data || data.end===data.tagEnd || !rows.has(area.top)) throw Error("머리글이 있는 범위를 선택하세요.");
  if (filter) {
    const ref=rectangle(filter.attrs.ref);
    const headerOnly=ref.rows===1 && ref.top===area.top && ref.left===area.left && ref.right===area.right && !columns.size;
    if (!headerOnly && ref.a1!==area.a1) throw Error("기존 자동 필터 범위 "+ref.a1+"을 선택하세요.");
    if (foreign || (columns.size && !owned))
      throw Error("다른 필터 조건을 보호하기 위해 적용을 중단했습니다. 기존 조건을 먼저 해제하세요.");
  }
  if (sheet.zip.entries.has(sheet.rels)) walk(sheet.read(sheet.rels),n=>{
    if (n.name!=="Relationship" || n.attrs.TargetMode==="External" || !/\/(table|pivotTable)$/.test(n.attrs.Type)) return;
    walk(sheet.read(resolveRelTarget(sheet.rels,n.attrs.Target)),t=>{
      if (["table","location"].includes(t.name) && t.attrs.ref && intersects(rectangle(t.attrs.ref),area))
        throw Error("표 또는 피벗 영역은 지원하지 않습니다.");
    });
  });
  return {rows,previous,root,props,data,after,filter,sort,rules,read,owned,columns};
}

function rewrite(xml,info,area,hidden,conditions) {
  const clear=!conditions.length;
  const {rows,previous,root,props,data,after,filter,sort}=info;
  const p=root.prefix,edits=[],filtered=[];
  const present=[...rows.keys()].sort((a,b)=>a-b);
  let next=0;
  const missing=new Map();
  for (let i=area.top+1;i<=area.bottom;i++) {
    const row=rows.get(i);
    if (active(row) && !previous.has(i+1)) continue;
    const hide=hidden.has(i);
    if (hide) filtered.push(i+1);
    if (row) {
      if (active(row)!==hide) edits.push([row.start,row.tagEnd,attributes(tag(xml,row),{hidden:hide?1:null})]);
    } else if (hide) {
      while (next<present.length && present[next]<i) next++;
      const at=rows.get(present[next])?.start??xml.lastIndexOf("</",data.end-1);
      missing.set(at,(missing.get(at)??"")+"<"+p+'row r="'+(i+1)+'" hidden="1"/>');
    }
  }
  for (const [at,body] of missing) edits.push([at,at,body]);
  if (props) edits.push([props.start,props.tagEnd,attributes(tag(xml,props),{filterMode:clear?null:1})]);
  else if (!clear) edits.push([root.tagEnd,root.tagEnd,"<"+p+'sheetPr filterMode="1"/>']);
  const start=filter?.start??after.end;
  const open=filter?attributes(tag(xml,filter),{ref:area.a1}).replace(/\/>$/,">"):"<"+p+'autoFilter ref="'+area.a1+'">';
  const column=conditions.join("");
  const ext=clear?"":"<"+p+"extLst><"+p+'ext uri="'+uri+'"><hb:filtered xmlns:hb="'+uri+
    '" rows="'+filtered.join(" ")+'"/></'+p+"ext></"+p+"extLst>";
  const state=sort?xml.slice(sort.start,sort.end):"";
  edits.push([start,filter?.end??start,open+column+state+ext+"</"+p+"autoFilter>"]);
  return replace(xml,edits);
}

export function existingFilterRange(bytes,name) {
  let ref;
  walk(openSheet(bytes,name).xml,(n,p)=>{
    if (n.name==="autoFilter" && p?.name==="worksheet" && n.attrs.ref) ref=rectangle(n.attrs.ref).a1;
  });
  return ref;
}

function restore(info,area,request,col) {
  const {mode,asOf=new Date()}=request,filters=new Map();
  if (["clear","clearColumn","reapply"].includes(mode) && !info.owned)
    throw Error("해제하거나 재적용할 고급 필터가 없습니다.");
  if (mode==="clear") return filters;
  if (mode==="clearColumn" && !info.columns.has(col)) throw Error("해당 열에 필터가 없습니다.");
  for (const [index,node] of info.columns) {
    if (index===col && mode!=="reapply") continue;
    const options={...restoredRequest(node),range:area.a1,key:columnName(index+1),asOf};
    filters.set(index,{options,plan:filterPlan(options,true),saved:node.attrs});
  }
  if (mode!=="reapply" && mode!=="clearColumn") filters.set(col,{options:{...request,asOf},plan:filterPlan(request)});
  return filters;
}

export async function applyFilter(bytes,name,request) {
  if (request.mode==="copy") throw Error("복사는 문서를 변경하지 않습니다.");
  const {area,col}=filterPlan(request),region={source:area,target:area};
  let sheet=openSheet(bytes,name),info=context(sheet,area),cells=scan(sheet.xml,region);
  const filters=restore(info,area,request,col);
  recalc:for(const index of filters.keys()) for(let row=area.top+1;row<=area.bottom;row++) {
    if (!cells({row,col:index}).f) continue;
    const engine=await import("@betteroffice/xlsx");
    await engine.initWasm();
    sheet=openSheet(recalculate(engine,bytes),name);
    info=context(sheet,area);
    cells=scan(sheet.xml,region);
    break recalc;
  }
  const changes=new Map(),put=(path,xml)=>changes.set(path,strToU8(xml));
  const p=info.root.prefix,epoch=uses1904(bytes),conditions=[],hidden=new Set();
  for (const [index,{options,plan,saved}] of [...filters].sort(([a],[b])=>a-b)) {
    const entries=[];
    for(let row=area.top+1;row<=area.bottom;row++) {
      const cell=cells({row,col:index});
      entries.push({row,style:cell.style,...info.read(cell)});
    }
    const rule=condition(sheet,plan,options,entries,info.rules,put,p,epoch,saved);
    for (const entry of entries) if (!rule.match(entry)) hidden.add(entry.row);
    conditions.push("<"+p+'filterColumn colId="'+(index-area.left)+'">'+rule.xml+"</"+p+"filterColumn>");
  }
  put(sheet.path,rewrite(sheet.xml,info,area,hidden,conditions));
  return saveChanges(sheet,changes);
}

export function filterDates(bytes,name,request) {
  const {area,col}=filterPlan(request),sheet=openSheet(bytes,name);
  const cells=scan(sheet.xml,{source:area,target:area}),{read}=columnContext(sheet);
  const epoch=uses1904(bytes),days=new Set();
  for (let row=area.top+1;row<=area.bottom;row++) {
    const date=dayKey(read(cells({row,col})).value,epoch);
    if (date) days.add(date);
  }
  return [...days].sort();
}

function tsv(value) {
  const text=typeof value==="boolean"?String(value).toUpperCase():String(value);
  return /[\t\r\n"]/.test(text)?'"'+text.replaceAll('"','""')+'"':text;
}

export function visibleText(bytes,name,request) {
  const {area}=filterPlan(request),sheet=openSheet(bytes,name);
  const cells=scan(sheet.xml,{source:area,target:area}),rows=new Set(),cols=new Set();
  const {read}=columnContext(sheet,(n,p)=>{
    if (!active(n)) return;
    if (p?.name==="sheetData" && n.name==="row") rows.add(Number(n.attrs.r)-1);
    if (p?.name==="cols" && n.name==="col")
      for (let i=Math.max(area.left,n.attrs.min-1);i<=Math.min(area.right,n.attrs.max-1);i++) cols.add(i);
  });
  const epoch=uses1904(bytes),isDate=calendarStyles(sheet),lines=[];
  for (let row=area.top;row<=area.bottom;row++) {
    if (rows.has(row)) continue;
    const fields=[];
    for (let col=area.left;col<=area.right;col++) {
      if (cols.has(col)) continue;
      const cell=cells({row,col}),{error,value}=read(cell);
      if (cell.f && !cell.v) throw Error("수식을 재계산한 뒤 복사하세요.");
      const date=Number.isFinite(value) && isDate(cell.style)?calendarText(value,epoch):null;
      fields.push(tsv(error?cell.v?.text??"#N/A":date??value));
    }
    if (fields.length) lines.push(fields.join("\t"));
  }
  if (!lines.length) throw Error("복사할 셀이 없습니다.");
  return lines.join("\r\n");
}
