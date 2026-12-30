import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse,addSettings} from "./docxSettingsXml";
import {characterDelta,emptyPage,hasPageEdits,pageLayout,sides,type PageDraft,type PageInfo} from "./docxPageLayout";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const bodyPath="word/document.xml",settingsPath="word/settings.xml";
const children=(e:Element|undefined,name:string)=>Array.from(e?.children??[]).filter(n=>n.namespaceURI===W && n.localName===name);
const child=(e:Element|undefined,name:string)=>children(e,name)[0];
const attr=(e:Element|undefined,key:string)=>e?.getAttributeNS(W,key)??"";
const value=(e:Element|undefined,key:string)=>attr(child(e,key),"val");
const enabled=(e:Element|undefined,key:string)=>!!child(e,key) && !["0","off","false"].includes(value(e,key));
const number=(e:Element|undefined,key:string,defaultValue:number)=>Number(attr(e,key)||defaultValue);
const set=(e:Element,key:string,v:string|number)=>e.setAttributeNS(W,"w:"+key,String(v));
const encode=(x:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(x));
const sectionOrder="headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange".split(" ");
const settingsOrder=("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "+
  "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts "+
  "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader "+
  "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState "+
  "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView "+
  "trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme styleLockQFSet "+
  "defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone doNotHyphenateInCaps showEnvelope summaryLength "+
  "clickAndTypeStyle defaultTableStyle evenAndOddHeaders bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr").split(" ");

function ensure(parent:Element,name:string,order=sectionOrder) {
  const old=child(parent,name);
  if (old) return old;
  const next=Array.from(parent.children).find(e=>{
    const rank=order.indexOf(e.localName);
    return rank<0 || rank>order.indexOf(name);
  });
  return parent.insertBefore(parent.ownerDocument.createElementNS(W,"w:"+name),next??null);
}

export function ensureEvenAndOdd(settings:Element) {
  return ensure(settings,"evenAndOddHeaders",settingsOrder);
}

export function ensureNoteSettings(settings:Element,name:string) {
  return ensure(settings,name,settingsOrder);
}

export function ensureSectionProperty(section:Element,name:string) {
  return ensure(section,name);
}

function normalSize(styles?:Element) {
  const candidates=children(styles,"style").filter(s=>attr(s,"type")==="paragraph");
  const normal=candidates.find(s=>["1","on","true"].includes(attr(s,"default")))??candidates.find(s=>attr(s,"styleId")==="Normal");
  const base=child(child(child(styles,"docDefaults"),"rPrDefault"),"rPr");
  const size=Number(value(child(normal,"rPr"),"sz")||value(base,"sz"))/2;
  return size>0 && Number.isFinite(size)?size:11;
}

export function sectionNodes(body:Element) {
  const breaks=children(body,"p").flatMap(p=>children(child(p,"pPr"),"sectPr"));
  return [...breaks,child(body,"sectPr")];
}

function readPage(section:Element|undefined,normal:number):PageInfo {
  const size=child(section,"pgSz"),mar=child(section,"pgMar"),grid=child(section,"docGrid");
  return {width:number(size,"w",11906),height:number(size,"h",16838),
    top:number(mar,"top",1440),bottom:number(mar,"bottom",1440),
    left:number(mar,"left",1440),right:number(mar,"right",1440),
    gutter:number(mar,"gutter",0),rightBind:enabled(section,"rtlGutter"),
    grid:attr(grid,"type")||"default",line:number(grid,"linePitch",0),
    pitch:normal+number(grid,"charSpace",0)/4096,align:value(section,"vAlign")||"top"};
}

function writePage(section:Element,info:PageInfo,draft:PageDraft,normal:number) {
  if (draft.gutter || sides.some(k=>draft.margins[k])) {
    const existing=child(section,"pgMar");
    const mar=existing??ensure(section,"pgMar");
    if (!existing) {
      set(mar,"header",720);
      set(mar,"footer",720);
    }
    for (const k of sides) if (!existing || draft.margins[k]) set(mar,k,info[k]);
    if (!existing || draft.gutter) set(mar,"gutter",info.gutter);
  }
  if (draft.side) set(ensure(section,"rtlGutter"),"val",info.rightBind?1:0);
  if (draft.align) set(ensure(section,"vAlign"),"val",info.align);
  if (draft.pitch || draft.line) {
    const grid=ensure(section,"docGrid");
    set(grid,"type",info.grid);
    if (draft.pitch) set(grid,"charSpace",characterDelta(draft.pitch,normal));
    if (draft.line || !attr(grid,"linePitch")) set(grid,"linePitch",info.line);
  }
}

// Split at an explicit paragraph boundary, never at an estimated rendered page.
function splitCover(body:Element,index:number,section:Element) {
  const p=body.children[index];
  const props=child(p,"pPr")??p.insertBefore(p.ownerDocument.createElementNS(W,"w:pPr"),p.firstChild);
  const cover=section.cloneNode(true) as Element;
  props.appendChild(cover);
  set(ensure(section,"type"),"val","nextPage");
  child(section,"pgNumType")?.removeAttributeNS(W,"start");
  child(section,"titlePg")?.remove();
  return cover;
}

export function pageSource(bytes:Uint8Array) {
  const zip=readZipEntries(bytes);
  const doc=parse(zip.readEntryBytes(bodyPath)!,"document");
  const body=child(doc.documentElement,"body");
  const settingsData=zip.readEntryBytes(settingsPath);
  const settings=settingsData?parse(settingsData,"settings"):undefined;
  const root=settings?.documentElement;
  if (!body || settings?.getElementsByTagNameNS(W,"documentProtection").length ||
    doc.getElementsByTagNameNS(W,"permStart").length || doc.getElementsByTagNameNS(W,"sectPrChange").length)
    throw Error("보호 문서 또는 구역 변경 이력이 있는 문서는 편집할 수 없습니다.");
  const styleData=zip.readEntryBytes("word/styles.xml");
  const normal=normalSize(styleData?parse(styleData,"styles").documentElement:undefined);
  const mode=enabled(root,"bookFoldPrinting")?"book":enabled(root,"mirrorMargins")?"mirror":
    enabled(root,"gutterAtTop")?"top":"normal";
  const lockedMode=enabled(root,"printTwoOnOne")||enabled(root,"bookFoldRevPrinting");
  const pages=sectionNodes(body).map(section=>readPage(section,normal));
  const boundaries:{index:number;text:string}[]=[];
  for (const [index,p] of Array.from(body.children).entries()) {
    if (p.namespaceURI!==W || p.localName!=="p") continue;
    const props=child(p,"pPr");
    if (child(props,"sectPr")) break;
    const next=p.nextElementSibling;
    if (!next || !["p","tbl"].includes(next.localName) || child(props,"pPrChange") ||
        enabled(child(next,"pPr"),"pageBreakBefore") ||
        ["br","ins","del","moveFrom","moveTo","rPrChange"].some(tag=>p.getElementsByTagNameNS(W,tag).length)) continue;
    const text=Array.from(p.getElementsByTagNameNS(W,"t"),t=>t.textContent).join("").trim();
    if (text) boundaries.push({index,text:text.slice(0,50)});
  }
  function layout(index:number,draft:PageDraft) {
    if (!pages[index]) throw Error("편집할 구역을 확인하세요.");
    if (draft.mode && lockedMode) throw Error("기존 인쇄 방식을 확인하세요.");
    if (draft.firstEnd && (index!==0 || !boundaries.some(b=>String(b.index)===draft.firstEnd)))
      throw Error("첫 장의 마지막 문단을 확인하세요.");
    const result=pageLayout(pages[index],draft,mode,normal);
    if (draft.mode && draft.mode!==mode) {
      for (const [i,p] of pages.entries()) {
        if (i!==index || draft.firstEnd) pageLayout(p,emptyPage,draft.mode,normal);
      }
    }
    return result;
  }
  return {pages,normal,mode,lockedMode,boundaries,layout,
    createCopy(index:number,draft:PageDraft) {
      const {next}=layout(index,draft);
      const files:Record<string,Uint8Array>=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
      if (draft.mode && mode!==draft.mode) {
        const copy=settings?settings.cloneNode(true) as XMLDocument:addSettings(files);
        const s=copy.documentElement;
        for (const [key,choice] of [["mirrorMargins","mirror"],["bookFoldPrinting","book"],["gutterAtTop","top"]]) {
          if (draft.mode===choice) set(ensure(s,key,settingsOrder),"val",1);
          else child(s,key)?.remove();
        }
        files[settingsPath]=encode(copy);
      }
      if (hasPageEdits({...draft,mode:""})) {
        const copy=doc.cloneNode(true) as XMLDocument;
        const b=child(copy.documentElement,"body")!;
        const target=sectionNodes(b)[index]??b.appendChild(copy.createElementNS(W,"w:sectPr"));
        const section=draft.firstEnd?splitCover(b,Number(draft.firstEnd),target):target;
        writePage(section,next,draft,normal);
        files[bodyPath]=encode(copy);
      }
      return zipSync(files,{level:6});
    }};
}
export type PageSource=ReturnType<typeof pageSource>;
