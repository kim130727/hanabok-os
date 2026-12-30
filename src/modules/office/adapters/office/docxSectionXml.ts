import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {addSettings,parse} from "./docxSettingsXml";
import {ensureSectionProperty as ensure,sectionNodes} from "./docxPageXml";
import {edges,sectionLayout,sectionOrder,type SectionInfo,type SectionValues} from "./docxSections";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const part="word/document.xml",settingsPath="word/settings.xml";
const child=(p:Element|undefined,k:string)=>Array.from(p?.children??[]).find(e=>e.namespaceURI===W&&e.localName===k);
const attr=(e:Element|undefined,k:string)=>e?.getAttributeNS(W,k)??"";
const enabled=(e?:Element)=>!!e&&!["0","off","false"].includes(attr(e,"val"));
const set=(e:Element,k:string,v:string|number)=>v===""?e.removeAttributeNS(W,k):e.setAttributeNS(W,"w:"+k,String(v));
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const pt=(e:Element|undefined,k:string,fallback:number)=>String(Number(attr(e,k)||fallback)/20);

function readSection(s:Element|undefined,title:string,topBind:boolean):SectionInfo {
  const size=child(s,"pgSz"),mar=child(s,"pgMar"),cols=child(s,"cols"),num=child(s,"pgNumType");
  const unequal=!!cols && (!enabledByDefault(cols,"equalWidth")||!!child(cols,"col"));
  return {title,topBind,unequal,values:{
    width:pt(size,"w",11906),height:pt(size,"h",16838),top:pt(mar,"top",1440),bottom:pt(mar,"bottom",1440),
    left:pt(mar,"left",1440),right:pt(mar,"right",1440),gutter:pt(mar,"gutter",0),
    gap:pt(cols,"space",720),columns:unequal?String(cols!.getElementsByTagNameNS(W,"col").length||1):attr(cols,"num")||"1",
    format:attr(num,"fmt")||"decimal",start:attr(num,"start"),chapter:attr(num,"chapStyle"),separator:attr(num,"chapSep")||"hyphen"
  }};
}

function enabledByDefault(e:Element,k:string) {
  return !["0","off","false"].includes(attr(e,k));
}

function writeSection(s:Element,info:SectionInfo,d:SectionValues) {
  const next=sectionLayout(info,d);
  const changed=(k:keyof SectionValues)=>d[k]!==info.values[k];
  if (changed("width")||changed("height")) {
    const size=ensure(s,"pgSz");
    set(size,"w",next.width);
    set(size,"h",next.height);
    set(size,"orient",next.width>next.height?"landscape":"portrait");
    size.removeAttributeNS(W,"code");
  }
  const keys=Object.keys(edges) as (keyof typeof edges)[];
  if (keys.some(changed)) {
    const old=child(s,"pgMar");
    const mar=ensure(s,"pgMar");
    for (const k of keys) if (!old||changed(k)) set(mar,k,next[k]);
    if (!old) {set(mar,"header",720);set(mar,"footer",720);}
  }
  if (changed("columns")||changed("gap")) {
    const cols=ensure(s,"cols");
    set(cols,"num",next.columns);
    set(cols,"space",next.gap);
  }
  if (changed("format")||changed("start")||changed("chapter")||changed("separator")) {
    const num=ensure(s,"pgNumType");
    if (changed("format")) set(num,"fmt",d.format);
    if (changed("start")) set(num,"start",d.start);
    if (changed("chapter")||changed("separator")) {
      set(num,"chapStyle",d.chapter);
      set(num,"chapSep",d.chapter?d.separator:"");
    }
  }
}

// Keep each section's end paragraph and sectPr together. Only the final
// section stores its properties directly under the document body.
function groups(body:Element) {
  const sections:Element[][]=[[]];
  for (const e of Array.from(body.children)) {
    if (e.namespaceURI===W && e.localName==="sectPr") continue;
    sections[sections.length-1].push(e);
    if (child(child(e,"pPr"),"sectPr")) sections.push([]);
  }
  return sections;
}

function movementLimit(blocks:Element[][],nodes:(Element|undefined)[]) {
  if (nodes.length<2) return "구역이 두 개 이상이면 순서를 바꿀 수 있습니다.";
  for (const list of blocks) {
    if (list.at(-1)?.localName!=="p" || list.some(e=>e.namespaceURI!==W||!["p","tbl"].includes(e.localName)))
      return "본문 문단으로 끝나는 일반 구역만 이동할 수 있습니다.";
    const ranges=new Set<string>();
    let fields=0;
    for (const e of list) for (const el of e.getElementsByTagNameNS(W,"*")) {
      const name=el.localName;
      if (/^(bookmark|.*Range)(Start|End)$/.test(name)) {
        const id=name.replace(/(Start|End)$/,"")+":"+attr(el,"id");
        if (name.endsWith("Start")) ranges.add(id);
        else if (!ranges.delete(id)) return "구역 경계에 걸친 범위는 이동할 수 없습니다.";
      }
      if (name==="fldChar") {
        const kind=attr(el,"fldCharType");
        if (kind==="begin") fields++;
        if (kind==="end") fields--;
        if (fields<0) return "구역 경계에 걸친 필드는 이동할 수 없습니다.";
      }
      if (["ins","del","moveFrom","moveTo"].includes(name)) return "변경 추적 내용을 확인한 뒤 이동하세요.";
    }
    if (fields || ranges.size) return "구역 경계에 걸친 범위나 필드는 이동할 수 없습니다.";
  }
  for (const kind of ["headerReference","footerReference"]) {
    const types=nodes.map(s=>Array.from(s?.children??[]).filter(e=>e.localName===kind).map(e=>attr(e,"type")).sort().join(","));
    if (types.some(t=>t!==types[0])) return "이전 구역에서 이어지는 머리글·바닥글 연결을 보호하기 위해 이동을 제한합니다.";
  }
  return "";
}

function reorder(body:Element,order:number[]) {
  const blocks=groups(body),doc=body.ownerDocument;
  const nodes=sectionNodes(body).map(s=>s??doc.createElementNS(W,"w:sectPr"));
  for (const s of nodes) s.remove();
  for (const [position,index] of order.entries()) {
    const list=blocks[index];
    for (const block of list) body.appendChild(block);
    if (position===order.length-1) body.appendChild(nodes[index]);
    else {
      const last=list[list.length-1];
      const props=child(last,"pPr")??last.insertBefore(doc.createElementNS(W,"w:pPr"),last.firstChild);
      props.appendChild(nodes[index]);
    }
  }
}

function setBalance(settings:XMLDocument,balanced:boolean) {
  const root=settings.documentElement;
  let compat=child(root,"compat");
  if (!compat) {
    const later="docVars rsids mathPr uiCompat97To2003 attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator".split(" ");
    compat=root.insertBefore(settings.createElementNS(W,"w:compat"),Array.from(root.children).find(e=>later.includes(e.localName)||e.namespaceURI!==W)??null);
  }
  const earlier=["useSingleBorderforContiguousCells","wpJustification","noTabHangInd","noLeading","spaceForUL"];
  const flag=child(compat,"noColumnBalance")??compat.insertBefore(settings.createElementNS(W,"w:noColumnBalance"),
    Array.from(compat.children).find(e=>!earlier.includes(e.localName))??null);
  set(flag,"val",balanced?0:1);
}

export function sectionSource(bytes:Uint8Array) {
  const zip=readZipEntries(bytes);
  const doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body");
  const data=zip.readEntryBytes(settingsPath);
  const settings=data?parse(data,"settings"):undefined;
  const root=settings?.documentElement;
  if (!body||settings?.getElementsByTagNameNS(W,"documentProtection").length||
      ["permStart","sectPrChange","pPrChange"].some(k=>doc.getElementsByTagNameNS(W,k).length))
    throw Error("보호 문서 또는 문단·구역 변경 이력이 있는 문서는 구역을 편집할 수 없습니다.");
  const nodes=sectionNodes(body),blocks=groups(body);
  if (nodes.length!==blocks.length || nodes.filter(Boolean).length!==body.getElementsByTagNameNS(W,"sectPr").length ||
      child(body,"sectPr")&&body.lastElementChild!==child(body,"sectPr"))
    throw Error("중첩된 구역 구조를 확인하세요.");
  const sections=nodes.map((s,i)=>{
    const title=blocks[i].find(e=>e.textContent?.trim())?.textContent?.trim().slice(0,36)||"빈 구역";
    return readSection(s,title,enabled(child(root,"gutterAtTop")));
  });
  const balanced=!enabled(child(child(root,"compat"),"noColumnBalance"));
  const limit=movementLimit(blocks,nodes);
  return {sections,balanced,limit,
    createCopy(index:number,draft:SectionValues,target:number,balance:boolean) {
      const order=sectionOrder(nodes.length,index,target);
      if (index!==target && limit) throw Error(limit);
      const files:Record<string,Uint8Array>=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
      if (balance!==balanced) {
        const updated=settings?settings.cloneNode(true) as XMLDocument:addSettings(files);
        setBalance(updated,balance);
        files[settingsPath]=encode(updated);
      }
      const info=sections[index];
      const edited=(Object.keys(info.values) as (keyof SectionValues)[]).some(k=>draft[k]!==info.values[k]);
      if (edited||index!==target) {
        const copy=doc.cloneNode(true) as XMLDocument,b=child(copy.documentElement,"body")!;
        if (edited) writeSection(sectionNodes(b)[index]??b.appendChild(copy.createElementNS(W,"w:sectPr")),info,draft);
        if (index!==target) reorder(b,order);
        files[part]=encode(copy);
      }
      return zipSync(files,{level:6});
    }};
}
export type SectionSource=ReturnType<typeof sectionSource>;
