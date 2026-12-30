import {arrangement,type Arrangement} from "./docxShapeLayoutXml";
import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {W,part,child,children,text} from "./docxTableXml";
import {alignments,changed,defaultBox,emu,kinds,sides,validate,validateBox,type Box,type Shape} from "./docxFloatingShape";

const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const a="http://schemas.openxmlformats.org/drawingml/2006/main";
const wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const namespaces={w:W,wp,a,wps};
const direct=(e:Element,ns:string,key:string)=>Array.from(e.children).find(c=>c.namespaceURI===ns&&c.localName===key);
const shapes=(e:Element)=>Array.from(e.getElementsByTagNameNS(wps,"wsp"));
const story=(e:Element)=>direct(e,wps,"txbx")??direct(e,wps,"linkedTxbx");

function append(parent:Element,tag:string,attrs:Record<string,string|number>={}) {
  const prefix=tag.split(":")[0] as keyof typeof namespaces;
  const e=parent.appendChild(parent.ownerDocument.createElementNS(namespaces[prefix],tag));
  for (const [key,v] of Object.entries(attrs)) e.setAttribute(key,String(v));
  return e;
}

// A linked story is identified by its head and each continuation's sequence number.
function connections(doc:XMLDocument) {
  return shapes(doc.documentElement).flatMap(e=>{
    const node=story(e);
    if (!node||node.localName==="txbx"&&!node.hasAttribute("id")) return [];
    const frame=e.parentElement?.parentElement?.parentElement;
    return [[frame&&direct(frame,wp,"docPr")?.getAttribute("id"),node.localName,node.getAttribute("id"),node.getAttribute("seq")]];
  });
}

function geometry(props:Element,d:Shape) {
  if (d.kind!=="freeform") {
    append(append(props,"a:prstGeom",{prst:d.kind}),"a:avLst");
    return;
  }
  const geom=append(props,"a:custGeom");
  for (const name of ["avLst","gdLst","ahLst","cxnLst"]) append(geom,"a:"+name);
  append(geom,"a:rect",{l:"l",t:"t",r:"r",b:"b"});
  const path=append(append(geom,"a:pathLst"),"a:path",{w:100,h:100,fill:d.closed?"norm":"none",stroke:1});
  d.points.forEach(({x,y},i)=>append(append(path,i?"a:lnTo":"a:moveTo"),"a:pt",{x,y}));
  if (d.closed) append(path,"a:close");
}

function applyBox(body:Element,box:Box,before?:Box) {
  if (box.align!==before?.align) body.setAttribute("anchor",box.align);
  for (const key of sides) {
    const value=emu(box.inset[key]);
    if (!before||value!==emu(before.inset[key])) body.setAttribute(key,String(value));
  }
}

function insert(p:Element,d:Shape,id:number) {
  const {w,h}=validate(d);
  const extent={cx:w,cy:h};
  const anchor=append(append(append(p,"w:r"),"w:drawing"),"wp:anchor",{
    distT:0,distB:0,distL:114300,distR:114300,simplePos:0,relativeHeight:251658240,
    behindDoc:0,locked:0,layoutInCell:1,allowOverlap:1,
  });
  append(anchor,"wp:simplePos",{x:0,y:0});
  for (const [axis,relativeFrom,offset] of [["H","column",d.x],["V","paragraph",d.y]]) {
    const position=append(anchor,"wp:position"+axis,{relativeFrom});
    append(position,"wp:posOffset").textContent=String(emu(offset,true));
  }
  append(anchor,"wp:extent",extent);
  append(anchor,"wp:wrapSquare",{wrapText:"bothSides"});
  append(anchor,"wp:docPr",{id,name:kinds[d.kind][0]+" "+id});
  const data=append(append(anchor,"a:graphic"),"a:graphicData",{uri:wps});
  const shape=append(data,"wps:wsp");
  append(shape,"wps:cNvSpPr");
  const props=append(shape,"wps:spPr");
  const xfrm=append(props,"a:xfrm",d.kind==="line"&&d.flip?{flipV:1}:{});
  append(xfrm,"a:off",{x:0,y:0});
  append(xfrm,"a:ext",extent);
  geometry(props,d);
  if (d.kind==="line"||d.kind==="freeform"&&!d.closed) append(props,"a:noFill");
  else append(append(props,"a:solidFill"),"a:srgbClr",{val:"DBEAFE"});
  const line=append(props,"a:ln",{w:19050});
  append(append(line,"a:solidFill"),"a:srgbClr",{val:"1D4ED8"});
  if (d.kind!=="line"&&d.label) {
    const content=append(append(shape,"wps:txbx"),"w:txbxContent");
    for (const line of d.label.split(/\r?\n/)) {
      const text=append(append(append(content,"w:p"),"w:r"),"w:t");
      text.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
      text.textContent=line;
    }
  }
  const body=append(shape,"wps:bodyPr",{wrap:"square"});
  if (d.kind!=="line"&&d.label) applyBox(body,d.box);
  append(body,"a:noAutofit");
}

function describe(shape:Element,index:number) {
  const node=story(shape),body=direct(shape,wps,"bodyPr");
  if (!node||!body) return [];
  const frame=shape.parentElement?.parentElement?.parentElement;
  if (!frame||frame.namespaceURI!==wp||frame.localName!=="anchor") return [];
  const size=direct(frame,wp,"extent");
  const w=Number(size?.getAttribute("cx")),h=Number(size?.getAttribute("cy"));
  const name=direct(frame,wp,"docPr")?.getAttribute("name")||"텍스트 상자 "+(index+1);
  const id=node.getAttribute("id"),seq=node.getAttribute("seq");
  let issue="";
  if (["1","true","on"].includes(frame.getAttribute("locked")??"")) issue="잠긴 도형입니다.";
  for (let e=frame.parentElement;e;e=e.parentElement)
    if (["AlternateContent","txbxContent","ins","del","moveFrom","moveTo","sdt"].includes(e.localName))
      issue="대체 콘텐츠나 변경 기록 안의 도형은 편집할 수 없습니다.";
  const align=(body.getAttribute("anchor")??"t") as Box["align"];
  if (!Object.hasOwn(alignments,align)||!Number.isFinite(w)||!Number.isFinite(h)||w<=0||h<=0)
    issue="상자의 정렬 또는 크기를 지원하지 않습니다.";
  const inset={...defaultBox.inset};
  for (const k of sides) if (body.hasAttribute(k)) {
    const value=Number(body.getAttribute(k));
    if (!Number.isSafeInteger(value)||value<0||value>2147483647) issue="기존 여백은 편집 범위를 벗어납니다.";
    inset[k]=String(value/12700);
  }
  return [{index,name,issue,w,h,initial:{align,inset},label:text(node).slice(0,160),
    link:id===null?"":"연결 "+id+" · "+(seq===null?"시작":"순서 "+seq)}];
}

export function shapeSource(bytes:Uint8Array,paraId:string|null,original:Uint8Array|null) {
  const zip=readZipEntries(bytes),doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body"),settings=zip.readEntryBytes("word/settings.xml");
  if (!body||settings&&parse(settings,"settings").getElementsByTagNameNS(W,"documentProtection").length||
      doc.getElementsByTagNameNS(W,"permStart").length) throw Error("보호 문서는 도형을 변경할 수 없습니다.");
  const links=JSON.stringify(connections(doc));
  if (original&&links!==JSON.stringify(connections(parse(readZipEntries(original).readEntryBytes(part)!,"document"))))
    throw Error("텍스트 상자 연결이 원본과 달라 사본 생성을 중단했습니다.");
  const paragraphs=children(body,"p"),boxes=shapes(body).flatMap(describe);
  const selected=paragraphs.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  function save(change:(root:Element)=>void) {
    const copy=doc.cloneNode(true) as XMLDocument;
    change(child(copy.documentElement,"body"));
    if (links!==JSON.stringify(connections(copy))) throw Error("텍스트 상자 연결을 확인하세요.");
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const key of zip.entries.keys()) files[key]=key===part?
      new TextEncoder().encode(new XMLSerializer().serializeToString(copy)):zip.readEntryBytes(key)!;
    return zipSync(files,{level:6});
  }
  function reservedIds() {
    const ids=new Set<number>();
    function collect(root:XMLDocument) {
      for (const e of Array.from(root.getElementsByTagNameNS(wp,"docPr"))) ids.add(Number(e.getAttribute("id")));
    }

    for (const key of zip.entries.keys()) {
      const name=/^word\/(header|footer)\d*\.xml$/i.exec(key);
      if (name) collect(parse(zip.readEntryBytes(key)!,name[1].toLowerCase()==="header"?"hdr":"ftr"));
    }
    return ids;
  }
  const reserved=reservedIds();
  return {
    layout:()=>arrangement(body,reserved),
    arrangeCopy:(state:Arrangement)=>save(root=>state.write(root)),
    boxes,selected:selected<0?paragraphs.length:selected,
    paragraphs:paragraphs.map((p,i)=>(i+1)+". "+(text(p).trim().slice(0,32)||"본문 문단")),
    create(index:number,d:Shape) {
      if (!Number.isInteger(index)||index<0||index>paragraphs.length) throw Error("기준 문단을 고르세요.");
      const ids=new Set(reserved);
      for (const e of Array.from(doc.getElementsByTagNameNS("*","*")))
        if (e.localName==="docPr"||e.localName==="cNvPr") ids.add(Number(e.getAttribute("id")));
      let id=1;
      while (ids.has(id)) id++;
      return save(root=>{
        const p=children(root,"p")[index]??root.insertBefore(root.ownerDocument.createElementNS(W,"w:p"),child(root,"sectPr")??null);
        if (p.getElementsByTagNameNS(W,"fldChar").length||p.getElementsByTagNameNS(W,"del").length)
          throw Error("필드나 삭제 기록이 없는 문단을 선택하세요.");
        insert(p,d,id);
      });
    },
    edit(index:number,box:Box) {
      const info=boxes[index];
      if (!info||info.issue) throw Error(info?.issue||"텍스트 상자를 선택하세요.");
      validateBox(box,info.w,info.h);
      if (!changed(info.initial,box)) throw Error("정렬이나 여백을 변경하세요.");
      return save(root=>applyBox(direct(shapes(root)[info.index],wps,"bodyPr")!,box,info.initial));
    }
  };
}
export type ShapeSource=ReturnType<typeof shapeSource>;
