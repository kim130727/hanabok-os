import {strToU8,zipSync} from "fflate";
import {openSheet,walk,assertWritable} from "./xlsxRangeParts.js";
import {rectangle,position} from "./xlsxRangeEdit.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {materializeRange} from "./xlsxCellStyle.js";
import {editStructure} from "./xlsxShiftCells.js";

const intersects=(a,b)=>a.left<=b.right && a.right>=b.left && a.top<=b.bottom && a.bottom>=b.top;
const inside=(a,p)=>a.left<=p.col && p.col<=a.right && a.top<=p.row && p.row<=a.bottom;
const addr=(r,c)=>columnName(c+1)+(r+1);
const tag=(xml,n)=>xml.slice(n.start,n.tagEnd);
const replace=(xml,n,value)=>xml.slice(0,n.start)+value+xml.slice(n.end);

function scan(xml,range) {
  const area=rectangle(range);
  if (area.count>4096) throw Error("한 번에 4,096셀까지 선택하세요.");
  const selected=[],merges=[],arrays=[];
  let group,after,table=false;
  walk(xml,(n,p)=>{
    assertWritable(n,p);
    if (p?.name==="worksheet") {
      if (n.name==="mergeCells") group=n;
      if (["sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter","sortState","dataConsolidate","customSheetViews"].includes(n.name)) after=n;
    }
    if (n.name==="tablePart" || n.name==="pivotTableParts") table=true;
    if (n.name==="mergeCell" && p?.name==="mergeCells") merges.push({...rectangle(n.attrs.ref),node:n});
    if (p?.name==="c" && ["v","is","f"].includes(n.name)) {
      p.occupied=true;
      if (n.name==="f") {
        p.formula=true;
        if (n.attrs.ref) arrays.push(rectangle(n.attrs.ref));
      }
    }
    if (n.name==="c" && p?.name==="row") {
      const point=position(n.attrs.r);
      if (inside(area,point)) selected.push({...n,...point});
    }
  });
  if (!after || (group?.attrs.count!=null && Number(group.attrs.count)!==merges.length))
    throw Error("시트의 병합 정보를 확인하세요.");
  const hits=merges.filter(m=>intersects(area,m));
  const match=hits.length===1?hits[0]:null;
  const occupied=selected.filter(c=>c.occupied);
  const warning=occupied.some(c=>c.row!==area.top || c.col!==area.left)
    ?"왼쪽 위 셀 밖에 값이나 수식이 있습니다. 데이터 손실을 막기 위해 병합할 수 없습니다.":"";
  return {area,match,hits,merges,selected,group,after,warning,arrays,table};
}

export function mergeInfo(bytes,name,range) {
  const {area,match,hits,warning}=scan(openSheet(bytes,name).xml,range);
  return {merged:match?.a1??"",multiple:hits.length>1,exact:match?.a1===area.a1,warning};
}

function addMerge(xml,info,ref) {
  const {group,after,merges}=info;
  const p=group?.prefix??after.prefix;
  const child="<"+p+'mergeCell ref="'+ref+'"/>';
  if (!group) return xml.slice(0,after.end)+"<"+p+'mergeCells count="1">'+child+"</"+p+"mergeCells>"+xml.slice(after.end);
  const open=attributes(tag(xml,group),{count:merges.length+1}).replace(/\/>$/,">");
  const body=merges.length?xml.slice(group.tagEnd,xml.lastIndexOf("</",group.end-1)):"";
  return replace(xml,group,open+body+child+"</"+p+"mergeCells>");
}

function checkTarget(info) {
  if (info.hits.length) throw Error("다른 병합 셀과 겹칩니다.");
  if (info.table || info.arrays.some(a=>intersects(a,info.area)) || info.selected.some(c=>c.attrs.cm || c.attrs.vm))
    throw Error("표나 배열 수식이 있는 영역은 병합할 수 없습니다.");
}

function copyMerge(xml,info,destination) {
  const start=position(destination.trim().toUpperCase());
  const {area,selected}=info;
  const ref=addr(start.row,start.col)+":"+addr(start.row+area.rows-1,start.col+area.cols-1);
  const target=scan(xml,ref);
  checkTarget(target);
  if (target.selected.some(c=>c.occupied || c.attrs.s || c.attrs.t))
    throw Error("값과 서식이 없는 빈 영역을 복사 대상으로 지정하세요.");
  if (info.table || info.arrays.some(a=>intersects(a,area))) throw Error("표나 배열 수식을 복사할 수 없습니다.");
  if (selected.some(c=>c.formula || c.attrs.cm || c.attrs.vm) || info.warning)
    throw Error("수식이나 숨은 값이 있는 병합 셀은 복사할 수 없습니다.");
  const copies=new Map();
  for (const cell of selected) {
    const r=addr(start.row+cell.row-area.top,start.col+cell.col-area.left);
    copies.set(r,attributes(tag(xml,cell),{r})+xml.slice(cell.tagEnd,cell.end));
  }
  const next=materializeRange(xml,target.area);
  const out=[];
  let at=0;
  walk(next,(cell,p)=>{
    if (cell.name!=="c" || p?.name!=="row" || !copies.has(cell.attrs.r)) return;
    out.push(next.slice(at,cell.start),copies.get(cell.attrs.r));
    at=cell.end;
    copies.delete(cell.attrs.r);
  });
  if (copies.size) throw Error("복사 위치를 확인하세요.");
  const copied=out.join("")+next.slice(at);
  return addMerge(copied,scan(copied,ref),ref);
}

export async function editMerge(bytes,name,range,{action,destination=""}) {
  const {path,zip,xml,read}=openSheet(bytes,name);
  const info=scan(xml,range);
  const {area,match,merges,group}=info;
  let next;
  if (action==="row" || action==="column") {
    const input=destination.trim().toUpperCase();
    if (!(action==="row"?/^[1-9]\d{0,6}$/:/^[A-Z]{1,3}$/).test(input))
      throw Error("삽입할 행 번호 또는 열 문자를 확인하세요.");
    const index=action==="row"?Number(input):position(input+"1").col+1;
    return editStructure(bytes,name,{command:"xlsx.970",axis:action,index});
  }
  if (action==="merge") {
    if (area.count<2) throw Error("두 셀 이상을 선택하세요.");
    checkTarget(info);
    if (info.warning) throw Error(info.warning);
    next=addMerge(xml,info,area.a1);
  } else {
    if (match?.a1!==area.a1) throw Error("병합된 영역 전체를 하나만 선택하세요.");
    if (action==="unmerge") {
      const body=xml.slice(group.tagEnd,match.node.start)+xml.slice(match.node.end,group.end);
      next=replace(xml,group,merges.length===1?"":attributes(tag(xml,group),{count:merges.length-1})+body);
    } else if (action==="copy") next=copyMerge(xml,info,destination);
    else throw Error("병합 작업을 선택하세요.");
  }
  const parts=Object.create(null);
  for (const key of zip.entries.keys()) parts[key]=key===path?strToU8(next):zip.readEntryBytes(key);
  // A copied shared string adds a reference but no new string.
  if (action==="copy" && info.selected.some(c=>c.attrs.t==="s")) {
    const key="xl/sharedStrings.xml",strings=read(key);
    walk(strings,n=>{
      if (n.name==="sst" && n.attrs.count!==undefined)
        parts[key]=strToU8(strings.slice(0,n.start)+attributes(tag(strings,n),{count:Number(n.attrs.count)+1})+strings.slice(n.tagEnd));
    });
  }
  return zipSync(parts,{level:6});
}
