import {zipSync} from "fflate";
import {walk,assertWritable} from "./xlsxRangeParts.js";
import {position,rectangle} from "./xlsxRangeEdit.js";
import {attributes} from "./xlsxDimensions.js";
import {materializeRange} from "./xlsxCellStyle.js";
import {address,contains,intersects,escapeText,tag,replace} from "./xlsxPasteParts.js";

export function scan(xml,{source,target},mode) {
  const cells=new Map(),columns=[],rows=new Map();
  const touches=r=>intersects(r,source)||intersects(r,target);
  walk(xml,(n,p)=>{
    assertWritable(n,p);
    if (mode==="widths") return;
    if (n.name==="mergeCell" && touches(rectangle(n.attrs.ref))) throw Error("병합 영역을 제외하고 선택하세요.");
    if (n.name==="col" && p?.name==="cols" && n.attrs.style) columns.push(n.attrs);
    if (n.name==="row" && n.attrs.s!==undefined) rows.set(Number(n.attrs.r)-1,n.attrs.s);
    if (p?.name==="c") {
      if (n.name==="f" && n.attrs.ref && touches(rectangle(n.attrs.ref)))
        throw Error("배열 또는 공유 수식 범위와 겹칩니다.");
      if (n.name==="v" || n.name==="is" || n.name==="f") p[n.name]=n;
      else p.extra=true;
    }
    if (n.name!=="c" || p?.name!=="row") return;
    const point=position(n.attrs.r);
    if (!contains(source,point) && !contains(target,point)) return;
    if (n.extra || n.attrs.cm || n.attrs.vm || (n.f && (!n.f.text || (n.f.attrs.t && n.f.attrs.t!=="normal"))))
      throw Error("특수 수식이나 확장 정보가 있는 셀은 지원하지 않습니다.");
    n.style=n.attrs.s??p.attrs.s??columns.find(c=>Number(c.min)<=point.col+1 && Number(c.max)>=point.col+1)?.style??0;
    cells.set(n.attrs.r,n);
  },new Set(["v"]));
  return point=>cells.get(address(point.row,point.col))??{
    attrs:{},style:rows.get(point.row)??columns.find(c=>Number(c.min)<=point.col+1 && Number(c.max)>=point.col+1)?.style??0
  };
}

export function copyContent(xml,src,p,formula) {
  let type=src.attrs.t,body="";
  if (formula) {
    type=undefined;
    body="<"+p+"f>"+escapeText(formula)+"</"+p+"f>";
  } else if (src.is) body=xml.slice(src.is.start,src.is.end);
  else if (src.v) {
    if (type==="str") {
      type="inlineStr";
      body="<"+p+"is><"+p+'t xml:space="preserve">'+escapeText(src.v.text??"")+"</"+p+"t></"+p+"is>";
    } else body=xml.slice(src.v.start,src.v.end);
  } else if (src.f) throw Error("수식 계산 결과가 없습니다. 재계산 후 다시 시도하세요.");
  return {type,body};
}

export function transferCells(sheet,plan,put,prepare) {
  // Always read from a single snapshot. A write never feeds a later copy.
  const xml=materializeRange(sheet.xml,plan.target);
  const cells=scan(xml,plan),edits=[];
  const write=prepare(cells,xml);
  let strings=0;
  for (const {from,to} of plan.pairs) {
    const src=cells(from),dest=cells(to);
    if (dest.start===undefined) throw Error("대상 셀을 찾을 수 없습니다.");
    const p=dest.prefix;
    const {type,body,s=dest.attrs.s}=write({xml,src,dest,p,from,to});
    strings+=Number(type==="s")-Number(dest.attrs.t==="s");
    const open=attributes(tag(xml,dest),{t:type??null,s:s??null}).replace(/\/>$/,">");
    edits.push([dest.start,dest.end,open+body+"</"+p+"c>"]);
  }
  if (strings) {
    const path="xl/sharedStrings.xml",sst=sheet.read(path);
    walk(sst,n=>{
      if (n.name==="sst" && n.attrs.count!==undefined) {
        const count=Number(n.attrs.count)+strings;
        put(path,sst.slice(0,n.start)+attributes(tag(sst,n),{count})+sst.slice(n.tagEnd));
      }
    });
  }
  return replace(xml,edits);
}

export function recalculate(engine,input) {
  const next=engine.openWorkbook(input);
  try {
    const status=next.recalculate();
    if (status.budgetExhausted || status.limitedCells.length || status.unevaluatedCells?.length)
      throw Error("수식을 재계산할 수 없어 변경하지 않았습니다.");
    return next.save();
  } finally {next.dispose();}
}

export function saveChanges(sheet,changes) {
  const parts=Object.create(null);
  for (const key of sheet.zip.entries.keys()) parts[key]=changes.get(key)??sheet.zip.readEntryBytes(key);
  return zipSync(parts,{level:6});
}
