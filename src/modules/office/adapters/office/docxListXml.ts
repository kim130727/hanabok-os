import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {checkPng,levelKey,numberPattern,validateLevel,type ListLevel,type ListEdit} from "./docxListLevels";

const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const V="urn:schemas-microsoft-com:vml";
const REL="http://schemas.openxmlformats.org/package/2006/relationships";
const CT="http://schemas.openxmlformats.org/package/2006/content-types";
const part="word/numbering.xml";
const relPath="word/_rels/numbering.xml.rels";
const typesPath="[Content_Types].xml";
const attr=(e:Element|undefined,k:string)=>e?.getAttributeNS(W,k)??"";
const set=(e:Element,k:string,v:string)=>e.setAttributeNS(W,"w:"+k,v);
const children=(e:Element|undefined,k:string)=>Array.from(e?.children??[]).filter(c=>c.namespaceURI===W && c.localName===k);
const child=(e:Element|undefined,k:string)=>children(e,k)[0];
const value=(e:Element|undefined,k:string)=>attr(child(e,k),"val");
const encode=(x:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(x));
const listOrder="start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr";

function parse(data:Uint8Array,root:string,namespace=W) {
  const source=new TextDecoder("utf-8",{fatal:true}).decode(data);
  if (/<!DOCTYPE/i.test(source)) throw Error("지원하지 않는 문서 구조입니다.");
  const xml=new DOMParser().parseFromString(source,"application/xml");
  if (xml.querySelector("parsererror") || xml.documentElement.namespaceURI!==namespace ||
      xml.documentElement.localName!==root) throw Error("문서의 "+root+" 구조를 확인하세요.");
  return xml;
}

function ensure(parent:Element,name:string,order=listOrder) {
  const old=child(parent,name);
  if (old) return old;
  const el=parent.ownerDocument.createElementNS(W,"w:"+name);
  const sequence=order.split(" ");
  parent.insertBefore(el,Array.from(parent.children).find(c=>sequence.indexOf(c.localName)>sequence.indexOf(name))??null);
  return el;
}

type Files=Record<string,Uint8Array>;
function addPicture(root:Element,files:Files,bytes:Uint8Array) {
  checkPng(bytes);
  const rels=files[relPath]?parse(files[relPath],"Relationships",REL):
    document.implementation.createDocument(REL,"Relationships");
  const types=parse(files[typesPath],"Types",CT);
  const ids=new Set(children(root,"numPicBullet").map(n=>attr(n,"numPicBulletId")));
  const links=new Set(Array.from(rels.documentElement.children,r=>r.getAttribute("Id")));
  let i=1;
  while (ids.has(String(i)) || links.has("rIdBullet"+i) || files["word/media/bullet"+i+".png"]) i++;
  const id=String(i),rid="rIdBullet"+id,target="media/bullet"+id+".png";
  files["word/"+target]=bytes;
  const rel=rels.createElementNS(REL,"Relationship");
  rel.setAttribute("Id",rid);
  rel.setAttribute("Target",target);
  rel.setAttribute("Type",R+"/image");
  rels.documentElement.appendChild(rel);
  files[relPath]=encode(rels);
  const type=types.createElementNS(CT,"Override");
  type.setAttribute("PartName","/word/"+target);
  type.setAttribute("ContentType","image/png");
  types.documentElement.appendChild(type);
  files[typesPath]=encode(types);

  const doc=root.ownerDocument;
  const bullet=doc.createElementNS(W,"w:numPicBullet");
  set(bullet,"numPicBulletId",id);
  root.insertBefore(bullet,child(root,"abstractNum")??child(root,"num"));
  const pict=bullet.appendChild(doc.createElementNS(W,"w:pict"));
  const rect=pict.appendChild(doc.createElementNS(V,"v:rect"));
  rect.setAttribute("style","width:10pt;height:10pt");
  rect.setAttribute("stroked","f");
  rect.setAttribute("filled","f");
  rect.appendChild(doc.createElementNS(V,"v:imagedata")).setAttributeNS(R,"r:id",rid);
  return id;
}

function applyLevel(level:Element,override:Element,info:ListLevel,edit:ListEdit,files:Files) {
  const error=validateLevel(info,edit);
  if (error) throw Error(error);
  const write=(name:string,v:string)=>set(ensure(level,name),"val",v);
  if (edit.start!==undefined) {
    set(ensure(override,"startOverride","startOverride lvl"),"val",edit.start);
    write("start",edit.start);
  }
  if (edit.restart!==undefined) write("lvlRestart",edit.restart);
  if (edit.mode) {
    const bullet=edit.mode==="symbol" || edit.mode==="picture";
    const format=ensure(level,"numFmt");
    format.removeAttributeNS(W,"format");
    write("numFmt",bullet?"bullet":"decimal");
    child(level,"lvlPicBulletId")?.remove();
    child(level,"isLgl")?.remove();
    child(child(level,"rPr"),"rFonts")?.remove();
    if (edit.mode==="legal") write("isLgl","1");
    if (edit.mode==="picture") write("lvlPicBulletId",addPicture(level.ownerDocument.documentElement,files,edit.picture!));
  }
  if (edit.mode || edit.prefix!==undefined || edit.suffix!==undefined) {
    ensure(level,"lvlText").removeAttributeNS(W,"null");
    write("lvlText",edit.mode==="symbol"?edit.symbol!:edit.mode==="picture"?"●":numberPattern(info,edit).pattern);
  }
  if (edit.align) write("lvlJc",edit.align);
  if (edit.tab!==undefined) {
    write("suff","tab");
    const p=ensure(level,"pPr");
    const tabs=ensure(p,"tabs","pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange");
    const pos=String(Math.round(Number(edit.tab)*20));
    for (const t of children(tabs,"tab")) {
      if (attr(t,"val")==="num") t.remove();
      else if (attr(t,"pos")===pos) throw Error("기존 사용자 탭과 다른 위치를 입력하세요.");
    }
    const tab=p.ownerDocument.createElementNS(W,"w:tab");
    set(tab,"val","num");
    set(tab,"pos",pos);
    tabs.insertBefore(tab,children(tabs,"tab").find(t=>Number(attr(t,"pos"))>Number(pos))??null);
  }
}

function unique(nodes:Element[],key:string) {
  const byId=new Map<string,Element>();
  for (const el of nodes) {
    const id=attr(el,key);
    if (!/^\d+$/.test(id) || byId.has(id)) throw Error("목록 식별자가 잘못되었거나 중복되었습니다.");
    byId.set(id,el);
  }
  return byId;
}

export function readLists(bytes:Uint8Array,selection?:{paraId:string;text:string}) {
  const zip=readZipEntries(bytes);
  const settings=zip.readEntryBytes("word/settings.xml");
  const body=parse(zip.readEntryBytes("word/document.xml")!,"document");
  if ((settings && parse(settings,"settings").getElementsByTagNameNS(W,"documentProtection").length) ||
      body.getElementsByTagNameNS(W,"permStart").length) throw Error("보호된 문서의 목록은 변경할 수 없습니다.");
  const data=zip.readEntryBytes(part);
  if (!data) throw Error("먼저 번호 매기기 또는 글머리 기호를 적용하세요.");
  const root=parse(data,"numbering").documentElement;
  const abstracts=unique(children(root,"abstractNum"),"abstractNumId");
  const lists=unique(children(root,"num"),"numId");
  const usage=new Map<string,string[]>();
  const matches:string[]=[];
  let selected="";
  for (const p of Array.from(body.getElementsByTagNameNS(W,"p"))) {
    const props=child(child(p,"pPr"),"numPr");
    const id=value(props,"numId");
    if (!id || id==="0") continue;
    const key=levelKey({id,depth:Number(value(props,"ilvl")||0)});
    const text=Array.from(p.getElementsByTagNameNS(W,"t"),t=>t.textContent).join("");
    const items=usage.get(key)??[];
    items.push(text.slice(0,60));
    usage.set(key,items);
    if (selection && selection.text===text) {
      matches.push(key);
      if (p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection.paraId) selected=key;
    }
  }
  const levels:ListLevel[]=[];
  const templates=new Map<string,Element>();
  for (const [id,num] of lists) {
    if (id==="0") continue;
    const abstract=abstracts.get(value(num,"abstractNumId"));
    if (!abstract) continue;
    const base=unique(children(abstract,"lvl"),"ilvl");
    const overrides=unique(children(num,"lvlOverride"),"ilvl");
    for (let depth=0;depth<=8;depth++) {
      const override=overrides.get(String(depth));
      const lvl=child(override,"lvl")??base.get(String(depth));
      if (!lvl || attr(lvl,"ilvl")!==String(depth)) continue;
      const key=levelKey({id,depth});
      templates.set(key,lvl);
      const items=usage.get(key);
      const tab=children(child(child(lvl,"pPr"),"tabs"),"tab").find(t=>attr(t,"val")==="num");
      levels.push({id,depth,sample:items?.[0]??"",count:items?.length??0,
        start:value(override,"startOverride")||value(lvl,"start")||"1",restart:value(lvl,"lvlRestart")||String(depth),
        format:value(lvl,"numFmt"),pattern:value(lvl,"lvlText"),align:value(lvl,"lvlJc")||"left",
        tab:tab?String(Number(attr(tab,"pos"))/20):"",picture:!!child(lvl,"lvlPicBulletId"),
        legal:!!child(lvl,"isLgl") && !["0","false","off"].includes(value(lvl,"isLgl"))});
    }
  }
  if (!levels.length) throw Error("편집 가능한 목록 수준이 없습니다. 먼저 번호 매기기를 적용하세요.");
  if (!selected && matches.length===1) selected=matches[0];
  const initial=levels.find(l=>levelKey(l)===selected)??levels.find(l=>l.count)??levels[0];
  return {levels,initial,createCopy(edits:Map<string,ListEdit>) {
    const files:Files=Object.create(null);
    for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
    const doc=root.ownerDocument.cloneNode(true) as XMLDocument;
    const targets=unique(children(doc.documentElement,"num"),"numId");
    // A list may share its abstract definition with other list instances.
    // Override only the edited levels on the chosen instance.
    for (const info of levels) {
      const key=levelKey(info),edit=edits.get(key);
      if (!edit) continue;
      const num=targets.get(info.id)!;
      let override=children(num,"lvlOverride").find(o=>attr(o,"ilvl")===String(info.depth));
      if (!override) {
        override=doc.createElementNS(W,"w:lvlOverride");
        set(override,"ilvl",String(info.depth));
        num.insertBefore(override,children(num,"lvlOverride").find(o=>Number(attr(o,"ilvl"))>info.depth)??null);
      }
      const level=child(override,"lvl")??override.appendChild(doc.importNode(templates.get(key)!,true));
      level.removeAttributeNS(W,"tentative");
      applyLevel(level,override,info,edit,files);
    }
    files[part]=encode(doc);
    return zipSync(files,{level:6});
  }};
}

export type ListSource=ReturnType<typeof readLists>;
