import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {sectionNodes} from "./docxPageXml";
import {W,part,children,child,attr,val,set,on,count,text,ensure} from "./docxTableXml";
import {defaultPlacement,placementChanged,placementPreview,readPosition,sides,toUnits,type Placement} from "./docxFloatTable";

type Selection={paraId:string|null;paragraphText:string};
const gaps=Object.keys(sides) as (keyof typeof sides)[];
const wordId="http://schemas.microsoft.com/office/word/2010/wordml";
const is=(el:Element|undefined,k:string)=>el?.namespaceURI===W&&el.localName===k;

function readPlacement(props?:Element):Placement {
  const p=child(props,"tblpPr");
  if (!p) return defaultPlacement;
  const gap={...defaultPlacement.gap};
  for (const k of gaps) gap[k]=String(count(p,k+"FromText",0)/20);
  return {floating:true,anchor:"",avoid:val(props,"tblOverlap")==="never",gap,
    horizontal:attr(p,"horzAnchor")||"text",vertical:attr(p,"vertAnchor")||"margin",
    x:readPosition(attr(p,"tblpX")),y:readPosition(attr(p,"tblpY")),
    xAlign:attr(p,"tblpXSpec")||"absolute",yAlign:attr(p,"tblpYSpec")||"absolute"};
}

function writePlacement(tbl:Element,old:Placement,d:Placement) {
  const props=ensure(tbl,"tblPr");
  if (!d.floating) {
    child(props,"tblpPr")?.remove();
    child(props,"tblOverlap")?.remove();
    return;
  }
  const p=ensure(props,"tblpPr");
  if (!old.floating||d.horizontal!==old.horizontal) set(p,"horzAnchor",d.horizontal);
  if (!old.floating||d.vertical!==old.vertical) set(p,"vertAnchor",d.vertical);
  function axis(key:string,align:string,absolute:string) {
    if (align==="absolute") {
      p.removeAttributeNS(W,key+"Spec");
      set(p,key,toUnits(absolute,true));
    } else {
      p.removeAttributeNS(W,key);
      set(p,key+"Spec",align);
    }
  }
  if (!old.floating||d.xAlign!==old.xAlign||d.x!==old.x) axis("tblpX",d.xAlign,d.x);
  if (!old.floating||d.yAlign!==old.yAlign||d.y!==old.y) axis("tblpY",d.yAlign,d.y);
  for (const k of gaps) if (!old.floating||d.gap[k]!==old.gap[k]) set(p,k+"FromText",toUnits(d.gap[k]));
  if (!old.floating||old.avoid!==d.avoid) set(ensure(props,"tblOverlap"),"val",d.avoid?"never":"overlap");
}

function frame(s:Element|undefined,tbl:Element,topBind:boolean) {
  const size=child(s,"pgSz"),m=child(s,"pgMar");
  const width=count(size,"w",11906),height=count(size,"h",16838),gutter=count(m,"gutter",0);
  const rtl=on(child(s,"rtlGutter"));
  const left=count(m,"left",1440)+(!topBind&&!rtl?gutter:0);
  const right=count(m,"right",1440)+(!topBind&&rtl?gutter:0);
  const top=Math.abs(count(m,"top",1440))+(topBind?gutter:0),bottom=Math.abs(count(m,"bottom",1440));
  const w=child(child(tbl,"tblPr"),"tblW"),unit=attr(w,"type"),raw=attr(w,"w");
  const grid=children(child(tbl,"tblGrid"),"gridCol").reduce((n,col)=>n+count(col,"w",0),0);
  const preferred=unit==="pct"?(width-left-right)*(raw.endsWith("%")?Number(raw.slice(0,-1))/100:Number(raw)/5000):
    unit==="dxa"?Number(raw):0;
  const tableWidth=Math.round(preferred||grid||width-left-right);
  const tableHeight=children(tbl,"tr").reduce((n,row)=>{
    const h=child(child(row,"trPr"),"trHeight");
    return n+(count(h,"val",0)||400);
  },0);
  return {width,height,left,right,top,bottom,tableWidth,tableHeight};
}

// Moving a table before a paragraph changes its logical anchor. Do not
// cross a section break, range endpoint, tracked change or another table.
function linked(e:Element) {
  return Array.from(e.getElementsByTagNameNS(W,"*")).some(el=>
    /^(bookmark|.*Range)(Start|End)$/.test(el.localName)||
    ["fldChar","instrText","ins","del","moveFrom","moveTo","sectPr","framePr","pPrChange","sdt","altChunk"].includes(el.localName));
}
function anchors(blocks:Element[],at:number) {
  const choices:{id:string;label:string}[]=[];
  if (linked(blocks[at])||is(blocks[at-1],"tbl")&&is(blocks[at+1],"tbl")) return choices;
  function safe(el:Element) {
    return is(el,"p")&&!linked(el);
  }
  function include(i:number) {
    if (is(blocks[i-1],"tbl")) return;
    const label=text(blocks[i]).trim().slice(0,50);
    if (label) choices.push({id:String(i),label});
  }
  for (let i=at-1;i>=0&&safe(blocks[i]);i--) include(i);
  choices.reverse();
  for (let i=at+1;i<blocks.length&&safe(blocks[i]);i++) include(i);
  return choices;
}

export function floatSource(bytes:Uint8Array,selection:Selection|null) {
  const zip=readZipEntries(bytes),doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body"),data=zip.readEntryBytes("word/settings.xml");
  const settings=data?parse(data,"settings"):undefined;
  if (!body||settings?.getElementsByTagNameNS(W,"documentProtection").length||
      ["permStart","sectPrChange","tblPrChange","tblGridChange","trPrChange","tcPrChange","cellIns","cellDel","cellMerge"]
        .some(k=>doc.getElementsByTagNameNS(W,k).length))
    throw Error("보호 문서 또는 표·구역 변경 이력이 있는 문서에서는 배치를 변경할 수 없습니다.");
  const sections=sectionNodes(body),blocks=Array.from(body.children);
  const ids=new Set<number>(),matches=new Set<number>();
  const topBind=on(child(settings?.documentElement,"gutterAtTop"));
  let section=0;
  const tables=blocks.flatMap((tbl,at)=>{
    if (is(tbl,"p")&&child(child(tbl,"pPr"),"sectPr")) section++;
    if (!is(tbl,"tbl")) return [];
    const props=child(tbl,"tblPr");
    const paragraphs=Array.from(tbl.getElementsByTagNameNS(W,"p"));
    let label="";
    for (const p of paragraphs) {
      const value=text(p);
      if (!label) label=value.trim().slice(0,40);
      if (selection?.paraId&&p.getAttributeNS(wordId,"paraId")===selection.paraId) ids.add(at);
      if (selection?.paragraphText&&value===selection.paragraphText) matches.add(at);
    }
    const problem=tbl.getElementsByTagNameNS(W,"tbl").length||children(props,"tblpPr").length>1||
      children(props,"tblOverlap").length>1?"중첩 표 또는 여러 배치 설정이 있는 표는 변경할 수 없습니다.":"";
    return [{at,label:label||"빈 표",section,problem,placement:readPlacement(props),
      box:frame(sections[section],tbl,topBind),anchors:anchors(blocks,at)}];
  });
  if (!tables.length) throw Error("본문의 표 안에 커서를 놓으세요.");
  const match=ids.size?ids:matches;
  const selected=match.size===1?tables.findIndex(t=>match.has(t.at)):-1;
  return {tables,selected,
    createCopy(index:number,d:Placement) {
      const table=tables[index];
      if (!table||table.problem) throw Error(table?.problem||"표를 선택하세요.");
      if (!placementChanged(table.placement,d)) throw Error("배치 설정을 변경하세요.");
      placementPreview(table.box,d);
      const copy=doc.cloneNode(true) as XMLDocument;
      const b=child(copy.documentElement,"body")!,tbl=b.children[table.at];
      writePlacement(tbl,table.placement,d);
      if (d.floating&&d.anchor) {
        if (!table.anchors.some(a=>a.id===d.anchor)) throw Error("앵커로 사용할 문단을 확인하세요.");
        b.insertBefore(tbl,b.children[Number(d.anchor)]);
      }
      const files:Record<string,Uint8Array>=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=key===part?
        new TextEncoder().encode(new XMLSerializer().serializeToString(copy)):zip.readEntryBytes(key)!;
      return zipSync(files,{level:6});
    }};
}
export type FloatSource=ReturnType<typeof floatSource>;
