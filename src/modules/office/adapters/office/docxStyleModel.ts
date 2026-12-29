import {readDefaults,writeDefaults,missingStyles,restrictFormatting} from "./styleDefaultsXml";
import {emptyDefaults} from "./docxStyleDefaults";
import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {kinds,validateStyles,type StyleKind,type StyleModel,type StyleUsage} from "./docxStyleGraph";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const children=(node:Element|undefined,key:string)=>node?
  Array.from(node.children).filter(e=>e.namespaceURI===W && e.localName===key):[];
const child=(node:Element|undefined,key:string)=>children(node,key)[0];
const attr=(el:Element|undefined,name:string)=>el?.getAttributeNS(W,name)??"";
const value=(node:Element|undefined,key:string)=>attr(child(node,key),"val");
const enabled=(node:Element,key:string)=>!!child(node,key) && !["0","false","off"].includes(value(node,key));
const numberOf=(node:Element)=>value(child(child(node,"pPr"),"numPr"),"numId");
const order="name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr".split(" ");
const pOrder="pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(" ");

function ensure(parent:Element,key:string,sequence:string[]) {
  const old=child(parent,key);
  if (old) return old;
  const node=parent.ownerDocument.createElementNS(W,"w:"+key);
  const after=Array.from(parent.children).find(e=>sequence.indexOf(e.localName)>sequence.indexOf(key));
  parent.insertBefore(node,after??null);
  return node;
}
function setValue(parent:Element,key:string,text:string,sequence=order) {
  if (!text) child(parent,key)?.remove();
  else ensure(parent,key,sequence).setAttributeNS(W,"w:val",text);
}
function setNumber(style:Element,id:string) {
  const p=child(style,"pPr");
  if (!id) { child(p,"numPr")?.remove(); return; }
  const num=ensure(p??ensure(style,"pPr",order),"numPr",pOrder);
  setValue(num,"numId",id,["ilvl","numId","numberingChange","ins"]);
}

export function readStyleModel(bytes:Uint8Array) {
  const zip=readZipEntries(bytes);
  function parse(part:string) {
    const data=zip.readEntryBytes("word/"+part+".xml");
    if (!data) return;
    const xml=new TextDecoder("utf-8",{fatal:true}).decode(data);
    if (/<!DOCTYPE/i.test(xml)) throw Error("지원하지 않는 문서 구조입니다.");
    const doc=new DOMParser().parseFromString(xml,"application/xml");
    if (doc.querySelector("parsererror") || doc.documentElement.namespaceURI!==W)
      throw Error("문서의 스타일 구조를 읽지 못했습니다.");
    return doc;
  }
  const settings=parse("settings");
  const styles=parse("styles");
  const main=parse("document");
  if (!styles || !main) throw Error("문서에 스타일 정의가 없습니다.");
  if (settings?.getElementsByTagNameNS(W,"documentProtection").length || main.getElementsByTagNameNS(W,"permStart").length)
    throw Error("보호된 문서의 스타일은 변경할 수 없습니다.");
  const nodes=children(styles.documentElement,"style");
  const tables=Array.from(main.getElementsByTagNameNS(W,"tbl"));
  const numbering=parse("numbering")?.documentElement;
  const abstracts=new Map(children(numbering,"abstractNum").map(a=>[attr(a,"abstractNumId"),a]));
  const model:StyleModel={
    styles:nodes.map(s=>{
      const id=attr(s,"styleId");
      const type=(attr(s,"type")||"paragraph") as StyleKind;
      if (!id || !Object.hasOwn(kinds,type)) throw Error("스타일 ID 또는 종류를 확인하세요.");
      return {id,type,name:value(s,"name")||id,base:value(s,"basedOn"),link:value(s,"link"),
        locked:enabled(s,"locked"),hidden:enabled(s,"hidden"),quick:enabled(s,"qFormat"),priority:value(s,"uiPriority"),
        isDefault:["1","true","on"].includes(attr(s,"default")),num:numberOf(s)};
    }),
    tables:tables.map(t=>value(child(t,"tblPr"),"tblStyle")),
    lists:children(numbering,"num").map(n=>{
      const abstract=value(n,"abstractNumId");
      const def=abstracts.get(abstract);
      return {id:attr(n,"numId"),abstract,link:value(def,"styleLink"),source:value(def,"numStyleLink"),
        levels:children(def,"lvl").map(l=>value(l,"pStyle")).filter(Boolean)};
    }),
  };
  if (!nodes.length) throw Error("표시할 스타일이 없습니다.");
  const refs=new Set<string>(), numbers=new Set<string>(), implicit=new Set<StyleKind>();
  const direct=new Map<string,number>();
  const examples=new Map<string,{paragraph:string;character:string;direct:string}>();
  const color=(props:Element|undefined)=>attr(child(props,"color"),"themeColor")||value(props,"color");
  const colors=new Map(nodes.map((node,i)=>[model.styles[i].id,color(child(node,"rPr"))]));
  for (const ref of Array.from(main.getElementsByTagNameNS(W,"rStyle"))) {
    const id=attr(ref,"val");
    if (id) refs.add(id);
  }
  for (const p of Array.from(main.getElementsByTagNameNS(W,"p"))) {
    const id=value(child(p,"pPr"),"pStyle");
    if (id) refs.add(id); else implicit.add("paragraph");
    const num=numberOf(p);
    if (num && num!=="0") numbers.add(num);
    for (const r of children(p,"r")) {
      const props=child(r,"rPr");
      const charId=value(props,"rStyle");
      if (charId) refs.add(charId); else implicit.add("character");
      const directColor=color(props);
      for (const key of [id,charId]) {
        if (key && (!examples.has(key) || (directColor && !examples.get(key)?.direct)))
          examples.set(key,{paragraph:id,character:charId,direct:directColor});
      }
      if (props && Array.from(props.children).some(e=>e.localName!=="rStyle")) {
        for (const key of [id,charId]) if (key) direct.set(key,(direct.get(key)??0)+1);
      }
    }
  }
  const usage:StyleUsage={refs:[...refs],numbers:[...numbers],implicit:[...implicit]};
  const defaults=readDefaults(styles.documentElement);
  const missing=missingStyles(main,model.styles).length;
  return {model,usage,direct,examples,colors,defaults,missing,canRestrict:!!settings,
    createCopy(next:StyleModel,draft=emptyDefaults) {
    const error=validateStyles(next);
    if (error) throw Error(error);
    const doc=styles.cloneNode(true) as XMLDocument;
    writeDefaults(doc.documentElement,draft,ensure,pOrder);
    const targets=children(doc.documentElement,"style");
    next.styles.forEach((s,i)=>{
      const before=model.styles[i],el=targets[i];
      if (!before && s.latent) {
        const latent=children(child(doc.documentElement,"latentStyles"),"lsdException").find(n=>attr(n,"name")===s.latent);
        if (!latent) throw Error("잠재 스타일을 찾을 수 없습니다.");
        latent.setAttributeNS(W,"w:semiHidden","0");
        latent.setAttributeNS(W,"w:unhideWhenUsed","0");
        latent.setAttributeNS(W,"w:qFormat",s.quick?"1":"0");
        const added=doc.createElementNS(W,"w:style");
        added.setAttributeNS(W,"w:type",s.type);
        added.setAttributeNS(W,"w:styleId",s.id);
        if (s.isDefault) added.setAttributeNS(W,"w:default","1");
        doc.documentElement.appendChild(added);
        setValue(added,"name",s.name.trim());
        setValue(added,"basedOn",s.base);
        setValue(added,"link",s.link);
        setValue(added,"hidden",s.hidden?"1":"");
        setValue(added,"uiPriority",s.priority);
        setValue(added,"qFormat",s.quick?"1":"");
        setValue(added,"locked",s.locked?"1":"0");
        if (s.num) setNumber(added,s.num);
        return;
      }
      if (s.id!==before.id || s.type!==before.type) throw Error("스타일 식별자가 변경되었습니다.");
      if (s.name!==before.name) setValue(el,"name",s.name.trim());
      if (s.base!==before.base) setValue(el,"basedOn",s.base);
      if (s.link!==before.link) setValue(el,"link",s.link);
      if (s.num!==before.num) setNumber(el,s.num);
      if (s.isDefault!==before.isDefault) {
        if (s.isDefault) el.setAttributeNS(W,"w:default","1");
        else el.removeAttributeNS(W,"default");
      }
      if (s.locked!==before.locked) setValue(el,"locked",s.locked?"1":"0");
      if (s.quick && !s.hidden && (s.quick!==before.quick || s.hidden!==before.hidden)) child(el,"semiHidden")?.remove();
      if (s.hidden!==before.hidden) setValue(el,"hidden",s.hidden?"1":"");
      if (s.quick!==before.quick) setValue(el,"qFormat",s.quick?"1":"");
      if (s.priority!==before.priority) setValue(el,"uiPriority",s.priority);
    });
    const files:Record<string,Uint8Array>=Object.create(null);
    for(const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
    const encode=(xml:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(xml));
    files["word/styles.xml"]=encode(doc);
    if (draft.restrict) {
      if (!settings) throw Error("설정 부품이 없습니다.");
      const copy=settings.cloneNode(true) as XMLDocument;
      restrictFormatting(copy);
      files["word/settings.xml"]=encode(copy);
    }
    if (draft.fallback || next.tables.some((id,i)=>id!==model.tables[i])) {
      const body=main.cloneNode(true) as XMLDocument;
      if (draft.fallback) for (const ref of missingStyles(body,next.styles)) ref.remove();
      const targets=Array.from(body.getElementsByTagNameNS(W,"tbl"));
      next.tables.forEach((id,i)=>{
        if (id===model.tables[i]) return;
        const props=ensure(targets[i],"tblPr",["tblPr","tblGrid","tr"]);
        const old=child(props,"tblStyle");
        if (!id) old?.remove();
        else {
          const el=old??body.createElementNS(W,"w:tblStyle");
          if (!old) props.insertBefore(el,props.firstChild);
          el.setAttributeNS(W,"w:val",id);
        }
      });
      files["word/document.xml"]=encode(body);
    }
    return zipSync(files,{level:6});
  }};
}
