import {cropUnits,differs,edges,mime,reset,type Format,type Kind} from "./docxPictureFormat";
import type {Asset} from "./docxPictureMedia";
import {parse} from "./docxSettingsXml";
import {W} from "./docxTableXml";

const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const a="http://schemas.openxmlformats.org/drawingml/2006/main";
const pic="http://schemas.openxmlformats.org/drawingml/2006/picture";
const r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rel="http://schemas.openxmlformats.org/package/2006/relationships";
const ct="http://schemas.openxmlformats.org/package/2006/content-types";
const svg="http://schemas.microsoft.com/office/drawing/2016/SVG/main";
const a14="http://schemas.microsoft.com/office/drawing/2010/main";
const find=(e:Element,ns:string,k:string)=>e.getElementsByTagNameNS(ns,k)[0];
const on=(e:Element|undefined,key:string)=>["1","true","on"].includes(e?.getAttribute(key)??"");

export function readFormat(e:Element) {
  const fill=find(e,pic,"blipFill"),properties=find(e,pic,"spPr");
  const rect=fill&&find(fill,a,"srcRect"),transform=properties&&find(properties,a,"xfrm");
  const crop={...reset.crop};
  for (const key of edges) {
    const raw=rect?.getAttribute(key)??"0";
    crop[key]=raw.endsWith("%")?raw.slice(0,-1):String(Number(raw)/1000);
  }
  const format={crop,flipH:on(transform,"flipH"),flipV:on(transform,"flipV")};
  let issue="";
  if (!fill||!properties||!find(fill,a,"stretch")) issue="늘이기 방식의 그림만 편집할 수 있습니다.";
  if (Array.from(e.getElementsByTagNameNS(a,"picLocks")).some(lock=>on(lock,"noCrop")||on(lock,"noRot")))
    issue="그림 서식이 제한되어 있습니다.";
  try {cropUnits(crop);} catch {issue="기존 자르기 비율을 지원하지 않습니다.";}
  const source=find(e,svg,"svgBlip")?"SVG":find(e,a14,"imgLayer")?"원본 포함":"";
  return {format,issue,source};
}

function add(parent:Element,ns:string,tag:string,attrs:Record<string,string>={}) {
  const el=parent.appendChild(parent.ownerDocument.createElementNS(ns,tag));
  for (const [k,v] of Object.entries(attrs)) el.setAttribute(k,v);
  return el;
}

function transformPicture(e:Element,d:Format) {
  const fill=find(e,pic,"blipFill"),props=find(e,pic,"spPr");
  const units=cropUnits(d.crop);
  const previous=readFormat(e).format;
  const cropChanged=edges.some(k=>Number(previous.crop[k])!==Number(d.crop[k]));
  let rect=find(fill,a,"srcRect");
  if (cropChanged&&edges.some(k=>units[k])) {
    if (!rect) {
      rect=add(fill,a,"a:srcRect");
      fill.insertBefore(rect,find(fill,a,"stretch"));
    }
    for (const k of edges) rect.setAttribute(k,String(units[k]));
  } else if (cropChanged) rect?.remove();
  let xfrm=find(props,a,"xfrm");
  if (!xfrm&&(d.flipH||d.flipV)) {
    xfrm=add(props,a,"a:xfrm");
    props.insertBefore(xfrm,props.firstChild);
    const extent=find(e,wp,"extent");
    add(xfrm,a,"a:off",{x:"0",y:"0"});
    add(xfrm,a,"a:ext",{cx:extent.getAttribute("cx")!,cy:extent.getAttribute("cy")!});
  }
  if (xfrm) for (const key of ["flipH","flipV"] as const) {
    if (previous[key]===d[key]) continue;
    if (d[key]) xfrm.setAttribute(key,"1");
    else xfrm.removeAttribute(key);
  }
}

export function applyFormat(e:Element,d:Format) {
  const {format,issue}=readFormat(e);
  if (issue) throw Error(issue);
  if (!differs(format,d)) throw Error("그림 서식을 변경하세요.");
  transformPicture(e,d);
}

type Files=Record<string,Uint8Array>;
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
export function appendPicture(p:Element,files:Files,asset:Asset,png:Uint8Array|undefined,d:Format) {
  const relPath="word/_rels/document.xml.rels",ctPath="[Content_Types].xml";
  const links=files[relPath]?parse(files[relPath],"Relationships",rel):
    document.implementation.createDocument(rel,"Relationships");
  const types=parse(files[ctPath],"Types",ct);
  const ids=new Set(Array.from(links.documentElement.children,l=>l.getAttribute("Id")));
  const names=new Set(Object.keys(files).map(n=>n.toLowerCase()));
  for (const item of Array.from(types.documentElement.children)) {
    const part=item.getAttribute("PartName");
    if (part) names.add(part.slice(1).toLowerCase());
  }
  function media(kind:Kind,data:Uint8Array) {
    let n=1;
    while (ids.has("rIdHb"+n)||names.has("word/media/hb"+n+"."+kind)) n++;
    const target="media/hb"+n+"."+kind,id="rIdHb"+n;
    files["word/"+target]=data;
    names.add("word/"+target);
    ids.add(id);
    add(links.documentElement,rel,"Relationship",{Id:id,Type:r+"/image",Target:target});
    add(types.documentElement,ct,"Override",{PartName:"/word/"+target,ContentType:mime[kind]});
    return id;
  }
  const original=media(asset.kind,asset.original);
  const display=png?media("png",png):original;
  files[relPath]=encode(links);
  files[ctPath]=encode(types);
  const used=new Set(Array.from(p.ownerDocument.getElementsByTagNameNS(wp,"docPr"),el=>Number(el.getAttribute("id"))));
  let next=1;
  while (used.has(next)) next++;
  const id=String(next),name=asset.kind.toUpperCase()+" 그림 "+id;
  const scale=Math.min(1,480/asset.width,640/asset.height)*9525;
  const size={cx:String(Math.round(asset.width*scale)),cy:String(Math.round(asset.height*scale))};
  const inline=add(add(add(p,W,"w:r"),W,"w:drawing"),wp,"wp:inline");
  add(inline,wp,"wp:extent",size);
  add(inline,wp,"wp:docPr",{id,name,descr:name});
  const graphic=add(add(inline,a,"a:graphic"),a,"a:graphicData",{uri:pic});
  const picture=add(graphic,pic,"pic:pic"),nv=add(picture,pic,"pic:nvPicPr");
  add(nv,pic,"pic:cNvPr",{id,name});
  add(nv,pic,"pic:cNvPicPr");
  const fill=add(picture,pic,"pic:blipFill"),blip=add(fill,a,"a:blip");
  blip.setAttributeNS(r,"r:embed",display);
  if (png) {
    const vector=asset.kind==="svg";
    const uri=vector?"{96DAC541-7B7A-43D3-8B79-37D633B846F1}":"{BEBA8EAE-BF5A-486c-A8C5-ECC9F3942E4B}";
    const ext=add(add(blip,a,"a:extLst"),a,"a:ext",{uri});
    const ref=vector?add(ext,svg,"asvg:svgBlip"):add(add(ext,a14,"a14:imgProps"),a14,"a14:imgLayer");
    ref.setAttributeNS(r,"r:embed",original);
  }
  add(add(fill,a,"a:stretch"),a,"a:fillRect");
  const props=add(picture,pic,"pic:spPr"),xfrm=add(props,a,"a:xfrm");
  add(xfrm,a,"a:off",{x:"0",y:"0"});
  add(xfrm,a,"a:ext",size);
  add(add(props,a,"a:prstGeom",{prst:"rect"}),a,"a:avLst");
  transformPicture(inline,d);
}
