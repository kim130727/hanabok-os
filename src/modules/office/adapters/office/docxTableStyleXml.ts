import {tableDocument} from "./docxCellXml";
import {parse} from "./docxSettingsXml";
import {W,attr,on,child,children,ensure,set,val} from "./docxTableXml";
import {changed,cnfKeys,layout,look,lookKeys,mask,regions,rowFlags,type Design,type Look,type Region} from "./docxTableStyle";

const enabled=(s:string)=>["true","1","on"].includes(s);
const condition=(style:Element|undefined,k:Region)=>children(style,"tblStylePr").find(e=>attr(e,"type")===k);
function activeRegions(flags:Look,d:Design):Record<Region,boolean> {
  return {
    firstRow:flags.firstRow,lastRow:flags.lastRow,firstCol:flags.firstColumn,lastCol:flags.lastColumn,
    band1Horz:!flags.noHBand||d.rows==="0",band2Horz:!flags.noHBand||d.rows==="0",
    band1Vert:!flags.noVBand||d.cols==="0",band2Vert:!flags.noVBand||d.cols==="0",
    nwCell:flags.firstRow&&flags.firstColumn,seCell:flags.lastRow&&flags.lastColumn
  };
}
export function readDesign(tbl:Element,style?:Element):Design {
  const pr=child(tbl,"tblPr"),options=child(pr,"tblLook");
  const size=(key:string)=>val(pr,key)||val(child(style,"tblPr"),key)||"1";
  const d:Design={fills:{},rows:size("tblStyleRowBandSize"),cols:size("tblStyleColBandSize"),keep:{}};
  const flags={} as Look,bits=parseInt(attr(options,"val")||(options?"0000":"04A0"),16);
  lookKeys.forEach((k,i)=>{flags[k]=attr(options,k)?enabled(attr(options,k)):!!(bits&(32<<i));});
  const active=activeRegions(flags,d);
  for (const k of regions) {
    const shd=child(child(condition(style,k),"tcPr"),"shd"),fill=attr(shd,"fill");
    if (active[k]&&attr(shd,"val")!=="nil"&&/^[0-9a-f]{6}$/i.test(fill)) d.fills[k]=fill.toUpperCase();
  }
  // Preserve switches for existing non-fill effects such as bold headers.
  const keep=d.keep!;
  if (style) {
    const has=(k:Region)=>!!condition(style,k)||!!child(style,"basedOn");
    if (flags.firstRow&&!d.fills.firstRow&&has("firstRow")) keep.firstRow=true;
    if (flags.lastRow&&!d.fills.lastRow&&has("lastRow")) keep.lastRow=true;
    if (flags.firstColumn&&!d.fills.firstCol&&has("firstCol")) keep.firstColumn=true;
    if (flags.lastColumn&&!d.fills.lastCol&&has("lastCol")) keep.lastColumn=true;
    if (!flags.noHBand&&!d.fills.band1Horz&&!d.fills.band2Horz&&(has("band1Horz")||has("band2Horz"))) keep.noHBand=false;
    if (!flags.noVBand&&!d.fills.band1Vert&&!d.fills.band2Vert&&(has("band1Vert")||has("band2Vert"))) keep.noVBand=false;
  }
  return d;
}
function append(parent:Element,k:string) {
  return parent.appendChild(parent.ownerDocument.createElementNS(W,"w:"+k));
}

function newStyle(doc:XMLDocument,base:Element|undefined,initial:Design,d:Design) {
  const all=children(doc.documentElement,"style");
  const ids=new Set(all.map(e=>attr(e,"styleId"))),names=new Set(all.map(e=>val(e,"name")));
  let n=1;
  while (ids.has("HanabokTable"+n)||names.has("하나복 표 "+n)) n++;
  const id="HanabokTable"+n;
  const style=base?doc.documentElement.appendChild(doc.importNode(base,true)):append(doc.documentElement,"style");
  style.removeAttributeNS(W,"default");
  set(style,"type","table");set(style,"styleId",id);set(style,"customStyle",1);
  for (const key of ["name","aliases","rsid","semiHidden","hidden"]) child(style,key)?.remove();
  const name=doc.createElementNS(W,"w:name");
  set(name,"val","하나복 표 "+n);
  style.insertBefore(name,style.firstChild);
  const active=activeRegions(look(d),d);
  for (const k of regions) {
    const fill=d.fills[k];
    let block=condition(style,k);
    if (initial.fills[k]===fill) {
      // A corner can turn on both edge flags. Don't accidentally reveal
      // dormant RGB fills, or drop unsupported shading elsewhere.
      const original=child(child(block,"tcPr"),"shd");
      if (fill||!active[k]||!(/^[0-9a-f]{6}$/i.test(attr(original,"fill")))) continue;
    }
    if (!block) {
      block=append(style,"tblStylePr");
      set(block,"type",k);
    }
    const cp=child(block,"tcPr")??append(block,"tcPr");
    child(cp,"shd")?.remove();
    if (fill) {
      const shd=ensure(cp,"shd");
      set(shd,"val","clear");set(shd,"color","auto");set(shd,"fill",fill);
    } else {
      if (!cp.children.length) cp.remove();
      if (!block.children.length) block.remove();
    }
  }
  return id;
}

function cnf(e:Element,bits:boolean[]) {
  set(e,"val",bits.map(Number).join(""));
  cnfKeys.forEach((k,i)=>set(e,k,Number(bits[i])));
}
function writeLook(e:Element,flags:Look) {
  set(e,"val",mask(flags,attr(e,"val")));
  for (const k of lookKeys) set(e,k,Number(flags[k]));
}
export function writeFlags(tbl:Element,d:Design,plan:ReturnType<typeof layout>,flags:Look) {
  children(tbl,"tr").forEach((tr,i)=>{
    const options=child(child(tr,"tblPrEx"),"tblLook");
    if (options) writeLook(options,flags);
    const rowBits=rowFlags(d,i,plan.length);
    cnf(ensure(ensure(tr,"trPr"),"cnfStyle"),rowBits);
    children(tr,"tc").forEach((tc,j)=>{
      const bits=plan[i][j].bits;
      cnf(ensure(ensure(tc,"tcPr"),"cnfStyle"),bits);
      for (const p of children(tc,"p")) {
        const current=child(child(p,"pPr"),"cnfStyle");
        if (current) cnf(current,bits);
      }
    });
  });
}

export function tableStyleSource(bytes:Uint8Array,selection:Parameters<typeof tableDocument>[1]) {
  const {tables,elements,selected,zip,copy}=tableDocument(bytes,selection,true);
  const data=zip.readEntryBytes("word/styles.xml");
  if (!data) throw Error("문서의 표 스타일 파일을 찾을 수 없습니다.");
  const styles=parse(data,"styles");
  const entries=children(styles.documentElement,"style").filter(e=>attr(e,"type")==="table");
  const base=elements.map((tbl,i)=>{
    const id=val(child(tbl,"tblPr"),"tblStyle");
    const found=entries.filter(e=>id?attr(e,"styleId")===id:enabled(attr(e,"default")));
    if ((id&&!found.length)||found.length>1) tables[i].problem="참조된 표 스타일을 확인하세요.";
    if (on(child(found[0],"locked"))) tables[i].problem="잠긴 표 스타일은 변경할 수 없습니다.";
    return found[0];
  });
  const designs=elements.map((tbl,i)=>readDesign(tbl,base[i]));
  const direct=elements.map(tbl=>children(tbl,"tr").map(tr=>children(tr,"tc").map(tc=>{
    const fill=attr(child(child(tc,"tcPr"),"shd"),"fill");
    return /^[0-9a-f]{6}$/i.test(fill)?fill:undefined;
  })));
  return {tables,selected:selected?.table??-1,designs,direct,
    createCopy(index:number,d:Design) {
      const table=tables[index],initial=designs[index];
      if (!table||table.problem||!changed(initial,d)) throw Error(table?.problem||"표 스타일을 변경하세요.");
      const plan=layout(table,d),flags=look(d);
      const next=styles.cloneNode(true) as XMLDocument;
      const id=newStyle(next,base[index],initial,d);
      return copy(index,tbl=>{
        const pr=ensure(tbl,"tblPr");
        set(ensure(pr,"tblStyle"),"val",id);
        set(ensure(pr,"tblStyleRowBandSize"),"val",d.rows);
        set(ensure(pr,"tblStyleColBandSize"),"val",d.cols);
        writeLook(ensure(pr,"tblLook"),flags);
        writeFlags(tbl,d,plan,flags);
      },next);
    }};
}
export type TableStyleSource=ReturnType<typeof tableStyleSource>;
