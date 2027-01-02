import {strToU8} from "fflate";
import {walk,openSheet} from "./xlsxRangeParts.js";
import {resolveRelTarget} from "./ooxmlPackage.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {tag,replace,escapeText,intersects} from "./xlsxPasteParts.js";
import {sortPalette} from "./xlsxCellStyle.js";
import {scan,transferCells,copyContent,recalculate,saveChanges} from "./xlsxCellTransfer.js";
import {sortPlan,sortContext,iconKeys,comparator} from "./xlsxSortKeys.js";
export {sortPlan};

function checkRelated(sheet,area) {
  if (!sheet.zip.entries.has(sheet.rels)) return;
  walk(sheet.read(sheet.rels),n=>{
    if (n.name!=="Relationship" || n.attrs.TargetMode==="External") return;
    const type=n.attrs.Type.split("/").at(-1);
    if (!/^(table|comments|threadedComment|pivotTable)$/i.test(type)) return;
    walk(sheet.read(resolveRelTarget(sheet.rels,n.attrs.Target)),part=>{
      if (["table","comment","ThreadedComment","location"].includes(part.name) &&
          part.attrs.ref && intersects(rectangle(part.attrs.ref),area))
        throw Error("표·피벗 또는 메모가 있는 영역은 정렬할 수 없습니다.");
    });
  });
}

function writeState(xml,plan,request,options,inFilter) {
  let after,filter,old,extension;
  walk(xml,(n,p)=>{
    if (p?.name==="worksheet") {
      if (["sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter"].includes(n.name)) after=n;
      if (n.name==="autoFilter") filter=n;
    }
    if (n.name==="sortState" && p?.name===(inFilter?"autoFilter":"worksheet")) old=n;
    if (n.name==="extLst" && p?.name==="autoFilter") extension=n;
  });
  const p=after.prefix;
  const attrs=Object.entries(options).map(([k,v])=>" "+k+'="'+escapeText(String(v)).replaceAll('"',"&quot;")+'"').join("");
  const state="<"+p+'sortState ref="'+plan.data+'" columnSort="'+Number(!!request.horizontal)+
    '" caseSensitive="'+Number(!!request.caseSensitive)+'"><'+p+'sortCondition ref="'+plan.keyRange+
    '" descending="'+Number(!!request.descending)+'"'+attrs+'/></'+p+'sortState>';
  if (old) return replace(xml,[[old.start,old.end,state]]);
  if (inFilter && filter.end===filter.tagEnd)
    return replace(xml,[[filter.start,filter.end,tag(xml,filter).replace(/\/>$/,">")+state+"</"+p+"autoFilter>"]]);
  const at=inFilter?extension?.start??xml.lastIndexOf("</",filter.end-1):after.end;
  return replace(xml,[[at,at,state]]);
}

export async function sortDetails(bytes,name,request) {
  const plan=sortPlan(request);
  const {area,point,start,end,lo,hi,example}=plan;
  let sheet=openSheet(bytes,name);
  const region={source:area,target:area};
  const check=scan(sheet.xml,region);
  checkRelated(sheet,area);
  const engine=await import("@betteroffice/xlsx");
  await engine.initWasm();
  // Refresh cached formula keys before sorting. The original input stays immutable.
  for (let i=start;i<=end;i++) if (check(point(i)).f) {
    sheet=openSheet(recalculate(engine,bytes),name);
    break;
  }
  const cells=scan(sheet.xml,region);
  const {indices,read,rules,inFilter}=sortContext(sheet,plan,request.horizontal);
  const entries=Array.from({length:plan.count},(_,k)=>{
    const index=k+start,cell=cells(point(index));
    return {index,style:cell.style,...read(cell)};
  });
  const changes=new Map(),put=(path,xml)=>changes.set(path,strToU8(xml));
  const options={sortBy:request.by==="custom"?"value":request.by};
  if (plan.list.length) options.customList=plan.list.join(",");
  let marker;
  if (example) {
    const sample=entries[(request.horizontal?example.col:example.row)-start];
    if (request.by==="icon") {
      options.iconSet=iconKeys(rules,plan,entries);
      if (sample.marker===undefined) throw Error("기준 셀에 아이콘이 없습니다.");
      options.iconId=sample.marker;
    } else {
      const palette=sortPalette(sheet,request.by,put);
      for (const entry of entries) entry.marker=palette.color(entry.style);
      if (!sample.marker) throw Error("기준 셀에 직접 지정한 RGB 또는 테마 색이 필요합니다.");
      options.dxfId=palette.record(sample.marker);
    }
    marker=sample.marker;
  }
  const ordered=indices.map(i=>entries[i-start]).sort(comparator(request,plan,marker));
  const pairs=[];
  // Only reorder visible slots. Equal keys retain their original order.
  indices.forEach((dest,k)=>{
    const src=ordered[k].index;
    if (src===dest) return;
    for(let j=lo;j<=hi;j++) pairs.push({from:point(src,j),to:point(dest,j)});
  });
  let book;
  try {
    const xml=transferCells(sheet,{...region,pairs},put,()=>({xml,src,p,from,to})=>{
      let formula;
      if (src.f) {
        book??=engine.openWorkbook(bytes);
        const [translated]=engine.translateFormulasOn(book,[{formula:src.f.text,from,to}]);
        if (!translated.ok) throw Error("수식 참조를 이동할 수 없습니다.");
        formula=translated.formula;
      }
      return {...copyContent(xml,src,p,formula),s:src.style};
    });
    put(sheet.path,writeState(xml,plan,request,options,inFilter));
    return recalculate(engine,saveChanges(sheet,changes));
  } finally {book?.dispose();}
}
