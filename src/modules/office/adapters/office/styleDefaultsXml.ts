import {encodeDefaults,type DefaultDraft,type Latent} from "./docxStyleDefaults";
import type {StyleNode} from "./docxStyleGraph";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const attr=(el:Element|undefined,name:string)=>el?.getAttributeNS(W,name)??"";
const child=(parent:Element|undefined,key:string)=>parent &&
  Array.from(parent.children).find(e=>e.namespaceURI===W && e.localName===key);
const set=(node:Element,key:string,value:string)=>node.setAttributeNS(W,"w:"+key,value);
const enabled=(value:string)=>["true","1","on"].includes(value);
const points=(value:string,factor:number)=>value?String(Number(value)/factor):"";

export function readDefaults(root:Element) {
  const defaults=child(root,"docDefaults");
  const run=child(child(defaults,"rPrDefault"),"rPr");
  const fonts=child(run,"rFonts");
  const spacing=child(child(child(defaults,"pPrDefault"),"pPr"),"spacing");
  const fontNames=new Set(["ascii","hAnsi","eastAsia","cs"].map(k=>
    attr(fonts,k==="cs"?"cstheme":k+"Theme")||attr(fonts,k)));
  const gap=(key:string)=>enabled(attr(spacing,key+"Autospacing"))?"자동":
    attr(spacing,key+"Lines")?points(attr(spacing,key+"Lines"),100)+"줄":points(attr(spacing,key),20);
  const rule=attr(spacing,"lineRule");
  const latent=child(root,"latentStyles");
  const entries:Latent[]=[];
  for (const node of Array.from(latent?.children??[])) {
    if (node.namespaceURI!==W || node.localName!=="lsdException" || !attr(node,"name")) continue;
    entries.push({name:attr(node,"name"),locked:enabled(attr(node,"locked")||attr(latent,"defLockedState")),
      priority:attr(node,"uiPriority")||attr(latent,"defUIPriority")});
  }
  return {entries,font:fontNames.size>1?"혼합":[...fontNames][0],
    size:points(attr(child(run,"sz"),"val"),2),before:gap("before"),after:gap("after"),
    line:rule==="exact"||rule==="atLeast"?points(attr(spacing,"line"),20)+"pt":points(attr(spacing,"line"),240)};
}

export function writeDefaults(root:Element,draft:DefaultDraft,
  ensure:(parent:Element,key:string,order:string[])=>Element,pOrder:string[]) {
  const values=encodeDefaults(draft);
  if (!Object.values(values).some(Boolean)) return;
  const defaults=ensure(root,"docDefaults",["docDefaults","latentStyles","style"]);
  if (values.font || values.size) {
    const run=ensure(ensure(defaults,"rPrDefault",["rPrDefault","pPrDefault"]),"rPr",[]);
    const order="rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");
    if (values.font) {
      const fonts=ensure(run,"rFonts",order);
      for(const key of ["ascii","hAnsi","eastAsia","cs"]) {
        fonts.removeAttributeNS(W,key==="cs"?"cstheme":key+"Theme");
        set(fonts,key,values.font);
      }
    }
    if (values.size) for (const key of ["sz","szCs"]) set(ensure(run,key,order),"val",values.size);
  }
  if (values.before || values.after || values.line) {
    const para=ensure(ensure(defaults,"pPrDefault",["rPrDefault","pPrDefault"]),"pPr",[]);
    const spacing=ensure(para,"spacing",pOrder);
    for(const key of ["before","after"] as const) if (values[key]) {
      spacing.removeAttributeNS(W,key+"Lines");
      spacing.removeAttributeNS(W,key+"Autospacing");
      set(spacing,key,values[key]);
    }
    if (values.line) {
      set(spacing,"lineRule","auto");
      set(spacing,"line",values.line);
    }
  }
}

// Only live paragraph and character references are candidates. Preserve
// historical formatting in tracked revisions and unrelated document parts.
export function missingStyles(doc:XMLDocument,styles:StyleNode[]) {
  const ids=new Map(styles.map(s=>[s.id,s.type]));
  const missing:Element[]=[];
  for(const [tag,kind,props] of [["pStyle","paragraph","pPr"],["rStyle","character","rPr"]]) {
    for(const ref of Array.from(doc.getElementsByTagNameNS(W,tag))) {
      const id=attr(ref,"val");
      if (ref.parentElement?.localName===props && ref.parentElement.parentElement?.localName===props[0] &&
          id && ids.get(id)!==kind) missing.push(ref);
    }
  }
  return missing;
}

export function restrictFormatting(settings:XMLDocument) {
  const root=settings.documentElement;
  if (settings.getElementsByTagNameNS(W,"documentProtection").length) throw Error("보호 설정을 변경할 수 없습니다.");
  const protection=settings.createElementNS(W,"w:documentProtection");
  set(protection,"edit","none");
  set(protection,"formatting","1");
  set(protection,"enforcement","1");
  // Keep protection after revision options and before all subsequent settings,
  // even if common markers such as defaultTabStop and compat are absent.
  const earlier=new Set(("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "+
    "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts "+
    "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader "+
    "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState "+
    "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge "+
    "revisionView trackRevisions doNotTrackMoves doNotTrackFormatting").split(" "));
  root.insertBefore(protection,Array.from(root.children).find(e=>!earlier.has(e.localName))??null);
}
