import {strToU8} from "fflate";
import {walk,openSheet} from "./xlsxRangeParts.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {attributes} from "./xlsxDimensions.js";
import {materializeRange} from "./xlsxCellStyle.js";
import {columnContext} from "./xlsxSortKeys.js";
import {scan,saveChanges,recalculate} from "./xlsxCellTransfer.js";
import {address,escapeText,intersects,replace,tag} from "./xlsxPasteParts.js";
import {sheetTables,tableHeaderError,tableIndex} from "./xlsxTableIndex.js";
import {columnToken,folded,reviseReferences} from "./xlsxTableReferences.js";
export {tableIndex,tableHeaderError};

const totals={count:["countNums",102],average:["average",101],min:["min",105],max:["max",104]};
const full=(a,bottom,right)=>rectangle(address(a.top,a.left)+":"+address(bottom,right));
const quote=s=>escapeText(s).replaceAll('"',"&quot;").replaceAll("$","&#36;");
const occupied=c=>!!(c.f || c.v || c.is);
const cut=n=>[n.start,n.end,""];
const patch=(xml,n,attrs)=>[n.start,n.tagEnd,attributes(tag(xml,n),attrs)];
const rangeLimit=4096;

function checkedHeader(columns,index,input) {
  const error=tableHeaderError(columns,index,input);
  if (error) throw Error(error);
  return input.trim();
}

function totalFormula(mode,formula,table,index) {
  if (mode==="custom") {
    const text=(formula??"").trim().replace(/^=/,"").trim();
    if (!text || text.length>8192 || /[!\x00-\x1f\\|{};]/.test(text) ||
        [...text.matchAll(/([\p{L}\d_.]+)\s*\(/gu)].some(m=>!/^(SUM|SUMPRODUCT|COUNT|COUNTA|MAX|MIN|AVERAGE|ROUND|ABS|IF|IFERROR|SUBTOTAL)$/i.test(m[1])))
      throw Error("현재 시트의 참조와 SUM, COUNT, AVERAGE 등 집계 수식을 입력하세요.");
    return text;
  }
  return "SUBTOTAL("+totals[mode][1]+","+table.name+columnToken(table.columns[index])+")";
}

function writeTotal(table,node,mode,formula) {
  const {xml}=table,p=node.prefix;
  const fn=mode==="custom"?"custom":totals[mode][0];
  const open=attributes(tag(xml,node),{totalsRowLabel:null,totalsRowFunction:fn});
  const item=mode==="custom"?"<"+p+"totalsRowFormula>"+escapeText(formula)+"</"+p+"totalsRowFormula>":"";
  if (node.end===node.tagEnd)
    return [node.start,node.end,item?open.replace(/\/>$/,">")+item+"</"+p+"tableColumn>":open];
  const at=node.formula?.start??xml.lastIndexOf("</",node.end-1);
  if (!node.formula && item && xml.slice(node.tagEnd,at).includes("extLst"))
    throw Error("확장 정보가 있는 열에는 사용자 총계를 추가할 수 없습니다.");
  return [node.start,node.end,open+xml.slice(node.tagEnd,at)+item+xml.slice(node.formula?.end??at,node.end)];
}

function checkArea(sheet,table,area,tables,resizing) {
  if (area.count>rangeLimit) throw Error("머리글과 총계를 포함해 4,096셀 이내의 표를 선택하세요.");
  if (tables.some(t=>t!==table && intersects(area,t.area))) throw Error("다른 표와 범위가 겹칩니다.");
  if (resizing && (table.sorts.length || table.buttons.some(n=>n.criteria)))
    throw Error("표의 정렬 또는 필터 조건을 먼저 해제하세요.");
  walk(sheet.xml,(n,p)=>{
    if (p?.name==="worksheet" && n.name==="autoFilter" && intersects(area,rectangle(n.attrs.ref)))
      throw Error("시트 필터와 범위가 겹칩니다.");
    if (n.name==="hyperlink" && intersects(area,rectangle(n.attrs.ref))) throw Error("하이퍼링크가 있는 표는 변경할 수 없습니다.");
    if (n.name==="pivotTableParts" || n.name==="pivotTablePart") throw Error("피벗 시트에서는 표를 변경할 수 없습니다.");
  });
}

// An Excel file has no separate manual-hidden flag. Only reveal rows excluded
// by a known value filter. Refuse ambiguous hidden rows for other filter types.
function removeFilter(table,sheet,cells,edits) {
  if (!table.filter) throw Error("제거할 표 필터가 없습니다.");
  const active=table.buttons.filter(n=>n.criteria);
  if (!active.length) return;
  const a=table.area;
  const {read}=columnContext(sheet);
  walk(sheet.xml,(n,p)=>{
    if (p?.name!=="sheetData" || n.name!=="row" || !["1","true"].includes(n.attrs.hidden)) return;
    const row=Number(n.attrs.r)-1;
    if (row<=a.top || row>a.bottom-table.totals) return;
    const excluded=active.some(({criteria,attrs})=>{
      if (criteria.name!=="filters" || (!criteria.values && !criteria.attrs.blank))
        throw Error("복잡한 조건이 숨긴 행이 있어 필터를 지울 수 없습니다.");
      const {value}=read(cells({row,col:a.left+Number(attrs.colId)}));
      if (value==="") return !["1","true"].includes(criteria.attrs.blank);
      return !criteria.values?.some(v=>folded(v)===folded(String(value)));
    });
    if (excluded) edits.push(patch(sheet.xml,n,{hidden:null}));
  });
}

export async function editTable(bytes,name,request) {
  const sheet=openSheet(bytes,name),tables=sheetTables(sheet);
  const table=tables.find(t=>t.name===request.table);
  if (!table || table.area.a1!==request.range) throw Error("표 범위가 변경되었습니다. 다시 선택하세요.");
  const {area:a,nodes,columns,xml,root,filter,group}=table;
  const {mode,index}=request,node=nodes[index];
  const total=Object.hasOwn(totals,mode) || mode==="custom";
  if (!node || !Number.isInteger(index)) throw Error("표 열을 선택하세요.");
  const rows=mode==="rows",column=mode==="column",drop=mode==="delete";
  if (drop && a.cols===1) throw Error("표에는 열이 하나 이상 필요합니다.");
  if (rows && (table.totals || nodes.some(n=>n.calculated))) throw Error("총계 행이나 계산 열이 있는 표는 아래로 확장할 수 없습니다.");
  const count=request.count??1;
  if (!Number.isInteger(count) || count<1 || count>rangeLimit) throw Error("확장할 행 수를 확인하세요.");
  const next=full(a,a.bottom+(rows?count:total && !table.totals?1:0),a.right+(column?1:drop?-1:0));
  const area=drop?a:next;
  checkArea(sheet,table,area,tables,rows||column||drop);
  const data=mode==="unfilter"?sheet.xml:materializeRange(sheet.xml,area);
  const cells=scan(data,{source:area,target:area}),entries=[],parts=[],rootAttrs={ref:next.a1};
  const p=root.prefix,changes=new Map(),put=(path,text)=>changes.set(path,text);
  const read=path=>changes.get(path)??sheet.read(path);
  let removed=0;
  function write(row,col,value,kind) {
    const c=cells({row,col}),q=c.prefix;
    if (c.attrs.t==="s") removed++;
    const open=attributes(tag(data,c),{t:kind==="header"?"inlineStr":null}).replace(/\/>$/,">");
    const text=escapeText(value);
    const body=kind==="header"?"<"+q+"is><"+q+"t>"+text+"</"+q+"t></"+q+"is>":"<"+q+"f>"+text+"</"+q+"f>";
    entries.push([c.start,c.end,open+body+"</"+q+"c>"]);
  }
  if (mode==="rename") {
    const header=checkedHeader(columns,index,request.header??"");
    if (header===columns[index]) throw Error("새 열 이름을 입력하세요.");
    parts.push(patch(xml,node,{name:quote(header)}));
    write(a.top,a.left+index,header,"header");
  } else if (column) {
    const top=cells({row:a.top,col:next.right});
    const original=columnContext(sheet).read(top).value;
    if (top.f || (occupied(top) && typeof original!=="string")) throw Error("오른쪽 열의 첫 셀에 문자 머리글이 필요합니다.");
    let header=request.header?.trim() || original;
    if (!header) {
      let i=columns.length+1;
      while (columns.some(s=>folded(s)==="COLUMN"+i)) i++;
      header="Column"+i;
    }
    header=checkedHeader(columns,-1,header);
    if (original && header!==original) throw Error("오른쪽 열의 기존 머리글을 보존하려면 같은 이름을 입력하세요.");
    if (!original) write(a.top,next.right,header,"header");
    const id=Math.max(...nodes.map(n=>Number(n.attrs.id)))+1,at=nodes.at(-1).end;
    parts.push([at,at,"<"+p+'tableColumn id="'+id+'" name="'+quote(header)+'"/>']);
  } else if (drop) {
    parts.push(cut(node));
    for (let row=a.top;row<=a.bottom;row++) {
      for (let col=a.left+index;col<=a.right;col++) {
        const c=cells({row,col});
        if (col===a.left+index) {
          if (c.attrs.t==="s") removed++;
          entries.push(cut(c));
        } else {
          if (c.f && /\$?[a-z]{1,3}\$?\d+/i.test(c.f.text.replace(/\[[^\]]*\]/g,"")))
            throw Error("이동할 열에 셀 주소 수식이 있습니다. 구조화 참조로 변경하세요.");
          entries.push(patch(data,c,{r:address(row,col-1)}));
        }
      }
    }
    for (const button of table.buttons) {
      const id=Number(button.attrs.colId);
      if (id===index) parts.push(cut(button));
      else if (id>index) parts.push(patch(xml,button,{colId:id-1}));
    }
  } else if (total) {
    if (!table.totals) for (let col=a.left;col<=a.right;col++)
      if (occupied(cells({row:next.bottom,col}))) throw Error("총계 행에 사용할 표 아래 행을 비워 주세요.");
    const formula=totalFormula(mode,request.formula,table,index);
    rootAttrs.totalsRowCount=1;
    rootAttrs.totalsRowShown=1;
    parts.push(writeTotal(table,node,mode,formula));
    write(next.bottom,a.left+index,formula,"formula");
  } else if (mode==="unfilter") {
    removeFilter(table,sheet,cells,entries);
    parts.push(cut(filter));
  } else if (!rows) throw Error("표 작업을 선택하세요.");
  if (column || drop) parts.push(patch(xml,group,{count:next.cols}));
  if (filter && mode!=="unfilter") parts.push(patch(xml,filter,{ref:full(next,next.bottom-(total?1:table.totals),next.right).a1}));
  parts.push(patch(xml,root,rootAttrs));
  put(table.path,replace(xml,parts));
  put(sheet.path,replace(data,entries));
  if (removed) {
    const path="xl/sharedStrings.xml",sst=read(path);
    walk(sst,n=>{
      if (n.name==="sst" && n.attrs.count!==undefined)
        put(path,replace(sst,[patch(sst,n,{count:Number(n.attrs.count)-removed})]));
    });
  }
  if (drop || mode==="rename")
    reviseReferences(sheet,table,columns[index],drop?null:request.header.trim(),read,put);
  const output=saveChanges(sheet,new Map([...changes].map(([key,text])=>[key,strToU8(text)])));
  const engine=await import("@betteroffice/xlsx");
  await engine.initWasm();
  const result=recalculate(engine,output);
  const check=openSheet(result,name),saved=sheetTables(check).find(t=>t.name===table.name);
  if (!saved || saved.area.a1!==next.a1 || (mode==="unfilter" && saved.filter))
    throw Error("표 구조를 저장할 수 없습니다.");
  if (mode==="custom") {
    const cell=scan(check.xml,{source:next,target:next})({row:next.bottom,col:a.left+index});
    if (!cell.f || cell.attrs.t==="e" || !cell.v) throw Error("사용자 수식의 결과와 참조를 확인하세요.");
  }
  return result;
}

// Compare the two editor snapshots at save time. Adjacent data already present
// on open is never silently absorbed. A gap ends automatic row growth.
function populated(sheet) {
  const result=new Set();
  walk(sheet.xml,(n,p)=>{
    if (p?.name==="c" && ["f","v","is"].includes(n.name)) result.add(p.attrs.r);
  });
  return result;
}

export async function expandTableInputs(original,bytes,tables) {
  if (!tables.length) return bytes;
  for (const sheet of new Set(tables.map(t=>t.sheet))) {
    const before=openSheet(original,sheet),after=openSheet(bytes,sheet);
    if (before.xml===after.xml) continue;
    const old=populated(before),now=populated(after);
    const current=sheetTables(after);
    for (const t of tables.filter(t=>t.sheet===sheet)) {
      const found=current.find(n=>n.name===t.name);
      const a=t.area;
      if (!found || a.a1!==found.area.a1 || found.sorts.length || found.buttons.some(b=>b.criteria) || a.count>rangeLimit) continue;
      const touchesNew=(top,left,bottom,right)=>{
        let fresh=false;
        for (let row=top;row<=bottom;row++) for (let col=left;col<=right;col++) {
          const ref=address(row,col);
          if (old.has(ref)) return false;
          if (now.has(ref)) fresh=true;
        }
        return fresh;
      };
      let end=a.bottom;
      if (!t.totals && !found.nodes.some(n=>n.calculated)) {
        while (end<1048575 && (end-a.top+2)*a.cols<=rangeLimit &&
               touchesNew(end+1,a.left,end+1,a.right)) end++;
      }
      const addColumn=a.right<16383 && (end-a.top+1)*(a.cols+1)<=rangeLimit &&
        touchesNew(a.top,a.right+1,end,a.right+1);
      if (end===a.bottom && !addColumn) continue;
      const target=full(a,end,a.right+Number(addColumn));
      if (current.some(other=>other!==found && intersects(other.area,target))) continue;
      const base={table:t.name,index:0};
      if (end>a.bottom) bytes=await editTable(bytes,sheet,{...base,range:a.a1,mode:"rows",count:end-a.bottom});
      if (addColumn) bytes=await editTable(bytes,sheet,{...base,range:full(a,end,a.right).a1,mode:"column"});
    }
  }
  return bytes;
}
