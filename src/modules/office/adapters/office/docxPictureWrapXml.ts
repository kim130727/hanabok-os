import {applyEffects,readEffects} from "./docxPictureEffectsXml";
import type {Effects} from "./docxPictureEffects";
import {appendPicture,applyFormat,readFormat} from "./docxPictureFormatXml";
import type {Format} from "./docxPictureFormat";
import type {Asset} from "./docxPictureMedia";
import {changes,horizontal,offset,vertical,type Placement} from "./docxPictureAnchor";
import {zipSync} from "fflate";
import {inspectOoxmlPackage,readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {W,part,child} from "./docxTableXml";
import {changed,contour,distance,keys,modes,rectangle,sameShape,sides,validate,type Draft,type Mode,type Side} from "./docxPictureWrap";

const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const a="http://schemas.openxmlformats.org/drawingml/2006/main";
const pic="http://schemas.openxmlformats.org/drawingml/2006/picture";
const r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels="http://schemas.openxmlformats.org/package/2006/relationships";
const node=(e:Element,k:string)=>Array.from(e.children).find(c=>c.namespaceURI===wp&&c.localName===k);
const make=(e:Element,k:string)=>e.ownerDocument.createElementNS(wp,"wp:"+k);
const wrapping=(e:Element)=>Array.from(e.children).find(c=>c.namespaceURI===wp&&c.localName.startsWith("wrap"));
const containers=(body:Element)=>Array.from(body.getElementsByTagNameNS(W,"drawing"))
  .flatMap(d=>Array.from(d.children).filter(e=>e.namespaceURI===wp&&["inline","anchor"].includes(e.localName)&&
    e.getElementsByTagNameNS(pic,"pic").length===1));

function read(container:Element):Draft {
  const wrap=wrapping(container),name=wrap?.localName,side=wrap?.getAttribute("wrapText");
  const gap={} as Draft["gap"];
  for (const k of keys) gap[k]=String(Number(wrap?.getAttribute(k)??container.getAttribute(k)??0)/12700);
  const shape=wrap&&node(wrap,"wrapPolygon");
  const points=Array.from(shape?.children??[]).filter(c=>c.namespaceURI===wp&&["start","lineTo"].includes(c.localName))
    .map(c=>({x:Number(c.getAttribute("x")??NaN),y:Number(c.getAttribute("y")??NaN)}));
  if (points.length>1&&sameShape([points[0]],points.slice(-1))) points.pop();
  return {mode:name&&Object.hasOwn(modes,name)?name as Mode:"wrapSquare",
    side:side&&Object.hasOwn(sides,side)?side as Side:"bothSides",gap,points:shape?points:rectangle};
}
function floating(inline:Element) {
  const anchor=make(inline,"anchor");
  for (const att of Array.from(inline.attributes)) anchor.setAttributeNS(att.namespaceURI,att.name,att.value);
  for (const [k,v] of Object.entries({simplePos:"0",relativeHeight:"251658240",behindDoc:"0",locked:"0",layoutInCell:"1",allowOverlap:"1"}))
    anchor.setAttribute(k,v);
  const simple=anchor.appendChild(make(anchor,"simplePos"));
  simple.setAttribute("x","0");simple.setAttribute("y","0");
  for (const [key,relative] of [["positionH","column"],["positionV","paragraph"]]) {
    const pos=anchor.appendChild(make(anchor,key));
    pos.setAttribute("relativeFrom",relative);
    pos.appendChild(make(anchor,"posOffset")).textContent="0";
  }
  while (inline.firstChild) anchor.appendChild(inline.firstChild);
  inline.replaceWith(anchor);
  return anchor;
}
function apply(e:Element,d:Draft,original:Draft) {
  const anchor=e.localName==="inline"?floating(e):e;
  const old=wrapping(anchor);
  const wrap=old?.localName===d.mode?old:make(anchor,d.mode);
  anchor.setAttribute("behindDoc","0");
  if (d.mode!=="wrapTopAndBottom") wrap.setAttribute("wrapText",d.side);
  for (const k of keys) {
    const value=String(distance(d.gap[k]));
    anchor.setAttribute(k,value);
    const vertical=k==="distT"||k==="distB";
    if (d.mode==="wrapSquare"||vertical===(d.mode==="wrapTopAndBottom")) wrap.setAttribute(k,value);
  }
  if (contour(d.mode)) {
    const polygon=old&&node(old,"wrapPolygon");
    if (polygon&&sameShape(d.points,original.points)) {
      if (old!==wrap) wrap.appendChild(polygon);
    } else {
      const shape=make(anchor,"wrapPolygon");
      shape.setAttribute("edited","1");
      [...d.points,d.points[0]].forEach(({x,y},i)=>{
        const point=shape.appendChild(make(anchor,i?"lineTo":"start"));
        point.setAttribute("x",String(x));point.setAttribute("y",String(y));
      });
      if (polygon&&old===wrap) polygon.replaceWith(shape);
      else wrap.appendChild(shape);
    }
  }
  if (!old) anchor.insertBefore(wrap,node(anchor,"docPr")!);
  else if (old!==wrap) old.replaceWith(wrap);
}

function readPlacement(e:Element):Placement {
  function axis(key:string,choices:typeof horizontal|typeof vertical) {
    if (e.localName==="inline") return {base:key==="positionH"?"column":"paragraph",pt:"0"};
    const pos=node(e,key),base=pos?.getAttribute("relativeFrom")??"";
    const value=pos&&node(pos,"posOffset")?.textContent?.trim();
    if (pos?.children.length===1&&Object.hasOwn(choices,base)&&value&&/^[+-]?\d+$/.test(value))
      return {base,pt:String(Number(value)/12700)};
    return {base:"",pt:"0"};
  }
  return {x:axis("positionH",horizontal),y:axis("positionV",vertical),
    locked:["1","true","on"].includes(e.getAttribute("locked")??"")};
}

function place(e:Element,initial:Placement,d:Placement) {
  const diff=changes(initial,d),inline=e.localName==="inline";
  if (!inline&&!diff.x&&!diff.y&&!diff.locked) throw Error("그림 위치 설정을 변경하세요.");
  const anchor=inline?floating(e):e;
  if (inline) {
    const wrap=make(anchor,"wrapSquare");
    wrap.setAttribute("wrapText","bothSides");
    anchor.insertBefore(wrap,node(anchor,"docPr")!);
  }
  if (diff.locked) anchor.setAttribute("locked",d.locked?"1":"0");
  for (const key of ["x","y"] as const) {
    if (!diff[key]) continue;
    const pos=node(anchor,key==="x"?"positionH":"positionV")!;
    pos.setAttribute("relativeFrom",d[key].base);
    const value=make(anchor,"posOffset");
    value.textContent=String(offset(d[key].pt));
    pos.replaceChildren(value);
  }
}

export type PictureHit={label:string;paragraph:string|null;ambiguous?:false}|{ambiguous:true};
export function pictureSource(bytes:Uint8Array,hit:PictureHit|null,paraId:string|null,allowInsert=false) {
  const zip=readZipEntries(bytes),doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body"),settings=zip.readEntryBytes("word/settings.xml");
  if (!body||settings&&parse(settings,"settings").getElementsByTagNameNS(W,"documentProtection").length||
      doc.getElementsByTagNameNS(W,"permStart").length) throw Error("보호된 문서는 그림 설정을 변경할 수 없습니다.");
  const rel=zip.readEntryBytes("word/_rels/document.xml.rels");
  const links=rel?Array.from(parse(rel,"Relationships",rels).documentElement.children):[];
  const all=containers(body);
  if (!allowInsert&&!all.length) throw Error("본문에 편집할 그림이 없습니다.");
  const paragraphs=Array.from(body.children).filter(e=>e.namespaceURI===W&&e.localName==="p");
  const pictures=all.map((e,i)=>{
    const props=node(e,"docPr"),extent=node(e,"extent"),wrap=wrapping(e);
    const name=props?.getAttribute("name")||"그림 "+(i+1),label=props?.getAttribute("descr")||name;
    const blip=e.getElementsByTagNameNS(a,"blip")[0],id=blip?.getAttributeNS(r,"embed");
    const href=links.find(l=>l.getAttribute("Id")===id&&l.getAttribute("Type")===r+"/image"&&!l.hasAttribute("TargetMode"))?.getAttribute("Target");
    let problem="",paragraph:Element|null=null;
    for (let ancestor=e.parentElement;ancestor&&ancestor!==body;ancestor=ancestor.parentElement) {
      if (ancestor.namespaceURI===W&&ancestor.localName==="p") paragraph=ancestor;
      if (["sdt","ins","del","moveFrom","moveTo","AlternateContent","txbxContent"].includes(ancestor.localName))
        problem="변경 기록, 대체 콘텐츠 또는 글상자 안의 그림은 편집할 수 없습니다.";
    }
    const cx=Number(extent?.getAttribute("cx")),cy=Number(extent?.getAttribute("cy"));
    if (e.getElementsByTagNameNS(a,"graphicData")[0]?.getAttribute("uri")!==pic)
      problem="그룹으로 묶인 그림은 따로 편집할 수 없습니다.";
    if (!props||!(cx>0&&cy>0)||!id||!paragraph) problem="그림의 크기와 포함된 이미지 정보를 확인하세요.";
    const inline=e.localName==="inline",placement=readPlacement(e);
    const noMove=["graphicFrameLocks","picLocks"].some(key=>Array.from(e.getElementsByTagNameNS(a,key))
      .some(lock=>["1","true","on"].includes(lock.getAttribute("noMove")??"")));
    const unsupported=!inline&&(["1","true","on"].includes(e.getAttribute("simplePos")??"")||
      !node(e,"positionH")||!node(e,"positionV")||!wrap);
    const positionProblem=problem||(noMove?"이동이 제한된 그림입니다.":unsupported?"이 그림의 좌표 방식은 지원하지 않습니다.":"");
    if (!problem&&placement.locked) problem="잠긴 그림은 변경할 수 없습니다.";
    return {...readFormat(e),effects:readEffects(e),label,name,cx,cy,problem,positionProblem,placement,href,inline,initial:read(e),unwrapped:inline||!wrap||wrap.localName==="wrapNone",
      paraId:paragraph?.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId"),
      block:paragraph?"body:p"+paragraphs.indexOf(paragraph):"",base:inline?"열 · 문단":
        [node(e,"positionH"),node(e,"positionV")].map(p=>p?.getAttribute("relativeFrom")||"").join(" · ")};
  });
  const ambiguous=hit?.ambiguous;
  if (hit?.ambiguous) hit=null;
  const candidates=pictures.map((_,i)=>i);
  const byLabel=candidates.filter(i=>hit?.label&&[pictures[i].label,pictures[i].name].includes(hit.label));
  const byId=(byLabel.length?byLabel:candidates).filter(i=>paraId&&pictures[i].paraId===paraId);
  const byBlock=byLabel.filter(i=>pictures[i].block===hit?.paragraph&&pictures[i].block!=="body:p-1");
  const selected=ambiguous?-1:byLabel.length===1?byLabel[0]:byId.length===1?byId[0]:byBlock.length===1?byBlock[0]:all.length===1&&!hit?.label?0:-1;
  function copyPicture(index:number,update:(e:Element)=>void) {
    return saveDocument(root=>update(containers(root)[index]));
  }
  function saveDocument(update:(root:Element,files:Record<string,Uint8Array>)=>void) {
    const copy=doc.cloneNode(true) as XMLDocument;
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const k of zip.entries.keys()) if (k!==part) files[k]=zip.readEntryBytes(k)!;
    update(child(copy.documentElement,"body"),files);
    files[part]=new TextEncoder().encode(new XMLSerializer().serializeToString(copy));
    return zipSync(files,{level:6});
  }
  const currentParagraph=paragraphs.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  return {pictures,selected,currentParagraph,
    paragraphs:allowInsert?paragraphs.map((p,i)=>(i+1)+". "+(p.textContent?.trim().slice(0,32)||"본문 문단")):[],
    effectsCopy(index:number,d:Effects) {
      const info=pictures[index];
      if (!info||info.problem) throw Error(info?.problem||"그림을 선택하세요.");
      return copyPicture(index,e=>applyEffects(e,d));
    },
    formatCopy(index:number,d:Format) {
      const info=pictures[index];
      if (!info||info.problem) throw Error(info?.problem||"그림을 선택하세요.");
      return copyPicture(index,e=>applyFormat(e,d));
    },
    async insertCopy(index:number,asset:Asset,d:Format) {
      if (!allowInsert||index<0||index>paragraphs.length||!Number.isInteger(index)) throw Error("삽입 위치를 선택하세요.");
      const png=asset.kind==="png"||asset.kind==="jpeg"?undefined:new Uint8Array(await asset.display.arrayBuffer());
      const bytes=saveDocument((root,files)=>{
        const p=Array.from(root.children).filter(e=>e.namespaceURI===W&&e.localName==="p")[index]??
          root.insertBefore(root.ownerDocument.createElementNS(W,"w:p"),child(root,"sectPr")??null);
        if (p.getElementsByTagNameNS(W,"fldChar").length||p.getElementsByTagNameNS(W,"del").length)
          throw Error("필드나 삭제 기록이 없는 문단을 선택하세요.");
        appendPicture(p,files,asset,png,d);
      });
      const issue=inspectOoxmlPackage(bytes,"docx").errors[0];
      if (issue) throw Error("그림을 추가한 사본의 구조와 이미지 한도를 확인하세요. "+issue);
      return bytes;
    },
    preview(index:number) {
      const path=pictures[index]?.href;
      if (!path||!/^media\/[^/\\]+\.(png|jpe?g)$/i.test(path)) return;
      const image=zip.readEntryBytes("word/"+path);
      if (image&&image.length<=8*1024*1024) return new Blob([new Uint8Array(image)],{type:/png$/i.test(path)?"image/png":"image/jpeg"});
    },
    createCopy(index:number,d:Draft) {
      const info=pictures[index];
      if (!info||info.problem) throw Error(info?.problem||"그림을 선택하세요.");
      validate(d);
      if (!info.unwrapped&&!changed(info.initial,d)) throw Error("감싸기 설정을 변경하세요.");
      return copyPicture(index,e=>apply(e,d,info.initial));
    },
    placeCopy(index:number,d:Placement) {
      const info=pictures[index];
      if (!info||info.positionProblem) throw Error(info?.positionProblem||"그림을 선택하세요.");
      return copyPicture(index,e=>place(e,info.placement,d));
    }};
}
export type PictureSource=ReturnType<typeof pictureSource>;
