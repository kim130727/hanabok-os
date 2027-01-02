import {strToU8,zipSync} from "fflate";
import {walk,openSheet,assertWritable} from "./xlsxRangeParts.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {position,rectangle} from "./xlsxRangeEdit.js";
import {shiftPlan,shiftKind,rewriteRefs} from "./xlsxShiftPlan.js";

const encode=s=>s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;");
const unsupported=()=>{throw Error("병합, 표, 보호, 링크, 메모, 그리기 또는 특수 수식 등 종속 항목이 있어 변경할 수 없습니다.");};
const disallowed=new Set(["mergeCell","autoFilter","tablePart","hyperlink","drawing","legacyDrawing","picture",
  "dataValidation","conditionalFormatting","pivotTableParts","extLst","protectedRanges","rowBreaks","colBreaks"]);

function inspect(xml,local,insert=false) {
  const merges=[],rows=[],cols=[],formulas=[],hiddenRows=new Set(),hiddenCols=new Set();
  let data,dimension,columns,total=0;
  walk(xml,(n,parent)=>{
    const a=n.attrs;
    if (local) assertWritable(n,parent);
    if (["worksheet","sheetData","row","c","cols","col","f"].includes(n.name) &&
      n.uri!=="http://schemas.openxmlformats.org/spreadsheetml/2006/main" &&
      n.uri!=="http://purl.oclc.org/ooxml/spreadsheetml/main") unsupported();
    if (n.name==="f" && parent?.name==="c") {
      if ((a.t && a.t!=="normal") || !n.text || n.prefix || (!local && parent.prefix)) unsupported();
      parent.formula=n;
      formulas.push(n);
    }
    if (!local) {
      if (["conditionalFormatting","dataValidation"].includes(n.name)) unsupported();
      return;
    }
    if (insert && n.name==="mergeCell" && parent?.name==="mergeCells" && !n.prefix) {
      merges.push(n);
      return;
    }
    if (disallowed.has(n.name) || n.prefix) unsupported();
    if (n.name==="sheetFormatPr" && ["1","true"].includes(a.zeroHeight)) unsupported();
    if (parent?.name==="worksheet") {
      if (n.name==="dimension") dimension=n;
      if (n.name==="sheetData") {
        if (data) unsupported();
        data=n;
      }
      if (n.name==="cols") {
        if (columns) unsupported();
        columns=n;
      }
    }
    if (parent?.name==="cols") {
      const min=Number(a.min),max=Number(a.max);
      if (n.name!=="col" || !Number.isInteger(min) || !Number.isInteger(max) ||
          min<1 || min<=(cols.at(-1)?.max??0) || min>max || max>16384) unsupported();
      cols.push({...n,min,max});
      if (["true","1"].includes(a.hidden) || Number(a.width)===0)
        for (let i=min;i<=max;i++) hiddenCols.add(i);
    }
    if (parent?.name==="row") {
      if (n.name!=="c" || !a.r || a.cm || a.vm) unsupported();
      const p=position(a.r);
      const cells=parent.cells??=[];
      if (p.row+1!==Number(parent.attrs.r) || p.col+1<=(cells.at(-1)?.col??0)) unsupported();
      cells.push({...n,col:p.col+1});
      if (++total>100000) throw Error("셀 10만 개를 넘는 시트는 구조 변경을 지원하지 않습니다.");
    }
    if (parent?.name==="sheetData") {
      const index=Number(a.r);
      if (n.name!=="row" || !Number.isInteger(index) || index<=(rows.at(-1)?.index??0) || index>1048576) unsupported();
      if (["1","true"].includes(a.hidden) || Number(a.ht)===0) hiddenRows.add(index);
      rows.push({...n,index});
    }
  });
  if (local && !data) unsupported();
  return {merges,data,dimension,columns,rows,cols,formulas,hiddenRows,hiddenCols};
}

function replace(xml,changes) {
  let i=0;
  const parts=[];
  for (const [node,text] of changes.sort(([a],[b])=>a.start-b.start)) {
    if (node.start<i) unsupported();
    parts.push(xml.slice(i,node.start),text);
    i=node.end;
  }
  return parts.join("")+xml.slice(i);
}

function shiftedSheet(xml,info,plan,name) {
  const {row,line,max,map,copies}=plan;
  const changes=[],rows=new Map();
  const tag=n=>xml.slice(n.start,n.tagEnd);
  const open=n=>tag(n).replace(/\/>$/,">");
  let minR=Infinity,minC=Infinity,maxR=0,maxC=0,cellCount=0;
  for (const merge of info.merges) {
    const {left,right,top,bottom}=rectangle(merge.attrs.ref);
    const x=c=>row?c+1:map(c+1,1),y=r=>row?map(r+1,1):r+1;
    if (x(right)>16384 || y(bottom)>1048576) throw Error("병합 영역이 시트 끝을 넘습니다.");
    const ref=columnName(x(left))+y(top)+":"+columnName(x(right))+y(bottom);
    changes.push([merge,attributes(tag(merge),{ref})+xml.slice(merge.tagEnd,merge.end)]);
    minR=Math.min(minR,y(top));maxR=Math.max(maxR,y(bottom));
    minC=Math.min(minC,x(left));maxC=Math.max(maxC,x(right));
  }
  function ensure(index) {
    if (index>1048576) throw Error("마지막 행을 넘겨 이동할 수 없습니다.");
    if (!rows.has(index)) rows.set(index,{cells:new Map()});
    return rows.get(index);
  }
  function put(cell,r,c,offset) {
    if (r===null || c===null) return;
    if (c>16384) throw Error("마지막 열을 넘겨 이동할 수 없습니다.");
    const cells=ensure(r).cells;
    if (cells.has(c)) unsupported();
    if (++cellCount>100000) throw Error("결과가 10만 셀을 넘습니다.");
    const address=columnName(c)+r;
    let body=xml.slice(cell.tagEnd,cell.end);
    if (cell.formula) {
      const f=cell.formula;
      const formula=rewriteRefs(f.text,plan,name,true,offset);
      body=xml.slice(cell.tagEnd,f.tagEnd)+encode(formula)+"</f>"+xml.slice(f.end,cell.end);
    }
    cells.set(c,attributes(tag(cell),{r:address})+body);
    minR=Math.min(minR,r);minC=Math.min(minC,c);
    maxR=Math.max(maxR,r);maxC=Math.max(maxC,c);
  }
  for (const source of info.rows) {
    const r=source.index;
    const original=row&&line?map(r,1):r;
    ensure(original).source=source;
    if (row && copies.has(r)) ensure(copies.get(r)).source=source;
    for (const cell of source.cells??[]) {
      const c=cell.col;
      put(cell,row?map(r,c):r,row?c:map(c,r),0);
      const n=row?r:c,copy=copies.get(n);
      if (copy) put(cell,row?copy:r,row?c:copy,copy-n);
    }
  }
  const ascending=([a],[b])=>a-b;
  const body=[...rows].sort(ascending).map(([r,{source,cells}])=>{
    const start=source?attributes(open(source),{r,spans:null}):'<row r="'+r+'">';
    return start+[...cells].sort(ascending).map(([,v])=>v).join("")+"</row>";
  }).join("");
  changes.push([info.data,open(info.data)+body+"</sheetData>"]);
  if (info.dimension) {
    const ref=maxR?columnName(minC)+minR+":"+columnName(maxC)+maxR:"A1";
    changes.push([info.dimension,attributes(tag(info.dimension),{ref})+xml.slice(info.dimension.tagEnd,info.dimension.end)]);
  }
  if (!row && line && info.columns) {
    const defs=new Map();
    for (const col of info.cols) {
      for (let i=col.min;i<=col.max;i++) {
        const out=map(i,1);
        if (out>max) throw Error("열 서식이 시트 끝을 넘습니다.");
        defs.set(out,col);
        if (copies.has(i)) defs.set(copies.get(i),col);
      }
    }
    const runs=[];
    for (const [index,col] of [...defs].sort(ascending)) {
      const last=runs.at(-1);
      if (last?.col===col && last.max+1===index) last.max=index;
      else runs.push({col,min:index,max:index});
    }
    const inner=runs.map(({col,min,max})=>attributes(tag(col),{min,max})+xml.slice(col.tagEnd,col.end)).join("");
    changes.push([info.columns,open(info.columns)+inner+"</cols>"]);
  }
  return replace(xml,changes);
}

// A blank full line inserted at the first edge shifts the merge. An
// insertion between its endpoints expands it and preserves the anchor.
function insertPlan({axis,index}) {
  const row=axis==="row",max=row?1048576:16384;
  if ((!row && axis!=="column") || !Number.isInteger(index) || index<1 || index>max)
    throw Error("삽입할 행 또는 열 위치를 확인하세요.");
  const map=n=>n>=index?n+1:n;
  return {row,line:true,max,map,copies:new Map(),interval:(a,b)=>[map(a),map(b)]};
}

export function shiftCells(bytes,name,request) {
  const {zip,path,read,xml}=openSheet(bytes,name);
  const insert=request.command==="xlsx.970";
  const info=inspect(xml,true,insert);
  const plan=insert?insertPlan(request):shiftPlan(request,shiftKind(request.command).row?info.hiddenRows:info.hiddenCols);
  const parts=Object.create(null);
  walk(read("xl/workbook.xml"),n=>{
    if (["definedName","workbookProtection","externalReference","pivotCaches"].includes(n.name)) unsupported();
  });
  for (const part of zip.entries.keys()) {
    if (/^xl\/(?:calcChain\.xml|pivotTables\/|externalLinks\/|charts\/)/i.test(part)) unsupported();
    if (part===path) parts[part]=strToU8(shiftedSheet(xml,info,plan,name));
    else if (/^xl\/worksheets\/[^/]+\.xml$/.test(part)) {
      const other=read(part);
      const edits=[];
      for (const f of inspect(other,false).formulas) {
        const next=rewriteRefs(f.text,plan,name,false);
        if (next!==f.text) edits.push([f,other.slice(f.start,f.tagEnd)+encode(next)+"</f>"]);
      }
      parts[part]=edits.length?strToU8(replace(other,edits)):zip.readEntryBytes(part);
    } else parts[part]=zip.readEntryBytes(part);
  }
  return zipSync(parts,{level:6});
}

// Opening a workbook alone can retain stale formula caches. Perform the
// calculation on an isolated handle before replacing the live document.
export async function editStructure(bytes,name,request) {
  const next=shiftCells(bytes,name,request);
  const {initWasm,openWorkbook}=await import("@betteroffice/xlsx");
  await initWasm();
  const workbook=openWorkbook(next);
  try {
    const result=workbook.recalculate();
    if (result.budgetExhausted || result.limitedCells.length || result.unevaluatedCells?.length)
      throw Error("계산할 수 없는 수식이 있어 셀을 이동하지 않았습니다.");
    return workbook.save();
  } finally {workbook.dispose();}
}
