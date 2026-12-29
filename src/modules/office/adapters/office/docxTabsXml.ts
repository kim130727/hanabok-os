import {parse,addSettings} from "./docxSettingsXml";
import {zipSync} from "fflate";
import {directionDocument} from "./docxDirection";
import {decimalSymbol,effectiveTabs,tabUnits,type TabStop} from "./docxTabs";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const settingsPath="word/settings.xml";
const children=(p:Element|undefined,name:string)=>Array.from(p?.children??[]).filter(e=>e.namespaceURI===W && e.localName===name);
const child=(p:Element|undefined,name:string)=>children(p,name)[0];
const attr=(e:Element|undefined,key:string)=>e?.getAttributeNS(W,key)??"";
const val=(e:Element|undefined,name:string)=>attr(child(e,name),"val");
const set=(e:Element,key:string,v:string)=>e.setAttributeNS(W,"w:"+key,v);
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
function stops(props?:Element):TabStop[] {
  const seen=new Set<number>();
  return children(child(props,"tabs"),"tab").map(t=>{
    const raw=attr(t,"pos"),pos=Number(raw);
    if (!/^-?\d+$/.test(raw) || !Number.isSafeInteger(pos) || seen.has(pos))
      throw Error("탭 위치가 잘못되었거나 중복되었습니다.");
    seen.add(pos);
    return {pos,original:pos,align:attr(t,"val"),leader:attr(t,"leader")||"none"};
  }).sort((a,b)=>a.pos-b.pos);
}

function styleTabs(root?:Element) {
  const defaults=stops(child(child(child(root,"docDefaults"),"pPrDefault"),"pPr"));
  const styles=new Map<string,Element>();
  let normal="";
  for (const s of children(root,"style")) {
    if ((attr(s,"type")||"paragraph")!=="paragraph") continue;
    const id=attr(s,"styleId");
    if (!id || styles.has(id)) throw Error("문단 스타일 ID를 확인하세요.");
    styles.set(id,s);
    if (["1","on","true"].includes(attr(s,"default"))) normal=id;
  }
  const cache=new Map<string,TabStop[]>();
  return (name:string)=>{
    const id=styles.has(name)?name:normal;
    const hit=cache.get(id);
    if (hit) return hit;
    const seen=new Set<string>();
    const layers:TabStop[][]=[];
    let next=id;
    while (next && styles.has(next)) {
      if (seen.has(next)) throw Error("문단 스타일 상속이 순환합니다.");
      seen.add(next);
      const style=styles.get(next)!;
      layers.push(stops(child(style,"pPr")));
      next=val(style,"basedOn");
    }
    const tabs=effectiveTabs(defaults,...layers.reverse());
    cache.set(id,tabs);
    return tabs;
  };
}

function writeTabs(p:Element,tabs:TabStop[]) {
  const make=(key:string)=>p.ownerDocument.createElementNS(W,"w:"+key);
  const props=child(p,"pPr")??p.insertBefore(make("pPr"),p.firstChild);
  let target=child(props,"tabs");
  if (!target) {
    const earlier="pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd".split(" ");
    target=props.insertBefore(make("tabs"),Array.from(props.children).find(e=>!earlier.includes(e.localName))??null);
  }
  const originals=new Map(children(target,"tab").map(t=>[Number(attr(t,"pos")),t]));
  for (const t of originals.values()) t.remove();
  for (const tab of tabs) {
    const node=(tab.original===undefined?undefined:originals.get(tab.original))??make("tab");
    if (Number(attr(node,"pos"))!==tab.pos || !attr(node,"pos")) set(node,"pos",String(tab.pos));
    if (attr(node,"val")!==tab.align) set(node,"val",tab.align);
    if ((attr(node,"leader")||"none")!==tab.leader) {
      if (tab.leader==="none") node.removeAttributeNS(W,"leader");
      else set(node,"leader",tab.leader);
    }
    target.appendChild(node);
  }
  if (!target.children.length && !target.attributes.length) target.remove();
}

type Files=Record<string,Uint8Array>;
function setting(root:Element,name:string,value:string) {
  let node=child(root,name);
  if (!node) {
    const prior=("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "+
      "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts "+
      "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader "+
      "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState "+
      "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge "+
      "revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme styleLockQFSet").split(" ");
    const after=Array.from(root.children).find(e=>name==="decimalSymbol"?
      e.localName==="listSeparator" || e.namespaceURI!==W && e.namespaceURI?.includes("word/2010"):
      !prior.includes(e.localName));
    node=root.insertBefore(root.ownerDocument.createElementNS(W,"w:"+name),after??null);
  }
  set(node,"val",value);
}

export function tabSource(bytes:Uint8Array,selection?:{paraId:string;text:string}) {
  const {xml,zip,paragraphs}=directionDocument(bytes,true);
  const styles=zip.readEntryBytes("word/styles.xml");
  const settingsBytes=zip.readEntryBytes(settingsPath);
  const settings=settingsBytes?parse(settingsBytes,"settings"):undefined;
  const inherited=styleTabs(styles?parse(styles,"styles").documentElement:undefined);
  const rows=paragraphs.map(({index,p,text})=>{
    const props=child(p,"pPr");
    const style=val(props,"pStyle");
    return {index,text:text.join(""),style,inherited:inherited(style),direct:stops(props)};
  });
  const matches=selection?paragraphs.filter((_,i)=>rows[i].text===selection.text):[];
  const selected=matches.length===1?matches[0]:matches.find(({p})=>
    p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection?.paraId);
  const interval=val(settings?.documentElement,"defaultTabStop");
  return {rows,initial:selected?paragraphs.indexOf(selected):0,interval:interval?String(Number(interval)/20):"",
    decimal:val(settings?.documentElement,"decimalSymbol"),
    createCopy(edits:Map<number,TabStop[]>,gap:string,locale:string) {
      const files:Files=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
      if (edits.size) {
        const copy=xml.cloneNode(true) as XMLDocument;
        const nodes=children(child(copy.documentElement,"body"),"p");
        for (const [i,tabs] of edits) writeTabs(nodes[rows[i].index],tabs);
        files["word/document.xml"]=encode(copy);
      }
      if (gap || locale) {
        const copy=settings?settings.cloneNode(true) as XMLDocument:addSettings(files);
        if (gap) setting(copy.documentElement,"defaultTabStop",String(tabUnits(gap,true)));
        if (locale) setting(copy.documentElement,"decimalSymbol",decimalSymbol(locale));
        files[settingsPath]=encode(copy);
      }
      return zipSync(files,{level:6});
    }};
}
export type TabSource=ReturnType<typeof tabSource>;
