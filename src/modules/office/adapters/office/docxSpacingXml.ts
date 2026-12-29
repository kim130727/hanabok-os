import {zipSync} from "fflate";
import {directionDocument} from "./docxDirection";
import {changesLine,encodeSpacing,spacingTargets,type SpacingDraft} from "./docxSpacing";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const order="pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(" ");
const child=(el:Element|undefined,name:string)=>el && Array.from(el.children).find(c=>c.namespaceURI===W && c.localName===name);
const attr=(el:Element|undefined,name:string)=>el?.getAttributeNS(W,name)??"";
const set=(el:Element,name:string,value:string)=>el.setAttributeNS(W,"w:"+name,value);
const flag=(v:string)=>["0","false","off"].includes(v)?"0":"1";

function readParagraph(p:Element) {
  const props=child(p,"pPr");
  const spacing=child(props,"spacing");
  const ind=child(props,"ind");
  const auto=(side:string)=>attr(spacing,side+"Autospacing") && flag(attr(spacing,side+"Autospacing"));
  const toggle=(name:string)=>child(props,name)?flag(attr(child(props,name),"val")):"";
  function indent(side:string,logical:string) {
    const chars=attr(ind,logical+"Chars")||attr(ind,side+"Chars");
    const val=attr(ind,logical)||attr(ind,side);
    if (chars) return Number(chars)/100+"자";
    return val?Number(val)/20+"pt":"";
  }
  const line=attr(spacing,"line");
  const rule=attr(spacing,"lineRule");
  return {style:attr(child(props,"pStyle"),"val"),contextual:toggle("contextualSpacing"),grid:toggle("snapToGrid"),
    before:auto("before"),after:auto("after"),align:attr(child(props,"jc"),"val"),
    left:indent("left","start"),right:indent("right","end"),direct:!!(line||rule),
    rule:rule||(line?"auto":""),height:line?String(Number(line)/(rule==="exact"||rule==="atLeast"?20:240)):""};
}

function applyParagraph(p:Element,draft:ReturnType<typeof encodeSpacing>,direct:boolean) {
  const make=(name:string)=>p.ownerDocument.createElementNS(W,"w:"+name);
  let props=child(p,"pPr");
  function ensure(name:string) {
    if (!props) props=p.insertBefore(make("pPr"),p.firstChild);
    const old=child(props,name);
    if (old) return old;
    const next=Array.from(props.children).find(e=>e.namespaceURI===W && order.indexOf(e.localName)>order.indexOf(name));
    return props.insertBefore(make(name),next??null);
  }
  function property(name:string,value:string) {
    if (value==="inherit") child(props,name)?.remove();
    else if (value) set(ensure(name),"val",value);
  }
  property("contextualSpacing",draft.contextual);
  property("snapToGrid",draft.grid);
  property("jc",draft.align);
  for (const side of ["before","after"] as const) {
    const name=side+"Autospacing";
    const value=draft[side];
    if (value==="inherit") child(props,"spacing")?.removeAttributeNS(W,name);
    else if (value) set(ensure("spacing"),name,value);
  }
  if (changesLine(draft.rule,draft.except,direct)) {
    if (draft.rule==="inherit") {
      const spacing=child(props,"spacing");
      spacing?.removeAttributeNS(W,"line");
      spacing?.removeAttributeNS(W,"lineRule");
    } else {
      const spacing=ensure("spacing");
      set(spacing,"line",draft.line);
      set(spacing,"lineRule",draft.rule);
    }
  }
  for (const side of ["left","right"] as const) {
    if (!draft[side]) continue;
    const ind=ensure("ind");
    const logical=side==="left"?"start":"end";
    const target=ind.hasAttributeNS(W,logical)||ind.hasAttributeNS(W,logical+"Chars")?logical:side;
    for (const key of [side,logical,side+"Chars",logical+"Chars"]) ind.removeAttributeNS(W,key);
    set(ind,target,draft[side]);
  }
}

export function spacingSource(bytes:Uint8Array,selection?:{paraId:string;text:string}) {
  const {zip,xml,paragraphs}=directionDocument(bytes);
  let block=0;
  const rows=paragraphs.map(({index,p,text},i)=>{
    const prev=paragraphs[i-1]?.p;
    if (prev && (p.previousElementSibling!==prev || child(child(prev,"pPr"),"sectPr"))) block++;
    return {index,block,text:text.join(""),...readParagraph(p)};
  });
  const matches=selection?paragraphs.filter((_,i)=>rows[i].text===selection.text):[];
  const selected=matches.length===1?matches[0]:matches.find(({p})=>
    p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection?.paraId);
  return {rows,initial:selected?paragraphs.indexOf(selected):0,
    createCopy(from:number,to:number,draft:SpacingDraft) {
      const values=encodeSpacing(draft);
      const targets=spacingTargets(rows,from,to,draft);
      if (!targets.length) throw Error("변경할 문단이 없습니다.");
      const doc=xml.cloneNode(true) as XMLDocument;
      const body=child(doc.documentElement,"body")!;
      const nodes=Array.from(body.children).filter(e=>e.namespaceURI===W && e.localName==="p");
      for (const row of targets) applyParagraph(nodes[row.index],values,row.direct);
      const files:Record<string,Uint8Array>=Object.create(null);
      for (const key of zip.entries.keys()) files[key]=key==="word/document.xml"?
        new TextEncoder().encode(new XMLSerializer().serializeToString(doc)):zip.readEntryBytes(key)!;
      return zipSync(files,{level:6});
    }};
}
export type SpacingSource=ReturnType<typeof spacingSource>;
