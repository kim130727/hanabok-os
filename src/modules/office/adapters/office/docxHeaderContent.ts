import {safeLink} from "./inputSafety.js";
import {pageCode,pageRuns,type StoryDraft} from "./docxHeaderFooter";

export const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const A="http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC="http://schemas.openxmlformats.org/drawingml/2006/picture";
export const WP="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
export const attr=(e:Element|undefined,k:string)=>e?.getAttributeNS(W,k)??"";
export const children=(e:Element|undefined,k:string)=>Array.from(e?.children??[]).filter(c=>c.namespaceURI===W&&c.localName===k);
export const child=(e:Element|undefined,k:string)=>children(e,k)[0];
export const all=(e:Element,k:string)=>Array.from(e.getElementsByTagNameNS(W,k));
export const set=(e:Element,k:string,v:string|number)=>e.setAttributeNS(W,"w:"+k,String(v));
export function add(e:Element,k:string,attrs:Record<string,string|number>={}) {
  const item=e.appendChild(e.ownerDocument.createElementNS(W,"w:"+k));
  for (const [name,value] of Object.entries(attrs)) set(item,name,value);
  return item;
}
function text(e:Element,value:string) {
  const t=add(add(e,"r"),"t");
  t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
  t.textContent=value;
}
function paragraph(root:Element,align:string) {
  const p=add(root,"p");
  add(add(p,"pPr"),"jc",{val:align});
  return p;
}

export function hidePage(root:Element) {
  let count=0;
  for (const field of all(root,"fldSimple")) {
    if (!pageCode(attr(field,"instr"))) continue;
    if (all(field,"fldSimple").length||all(field,"fldChar").length||all(field,"drawing").length)
      throw Error("다른 내용이 포함된 필드는 숨길 수 없습니다.");
    field.remove();count++;
  }
  for (const p of all(root,"p")) {
    const runs=all(p,"r").filter(r=>r.closest("p")===p);
    const tokens=runs.map(r=>{
      if (children(r,"fldChar").length>1) throw Error("한 글자 영역에 여러 필드가 있습니다.");
      return {marker:attr(child(r,"fldChar"),"fldCharType"),code:children(r,"instrText").map(t=>t.textContent).join("")};
    });
    for (const i of pageRuns(tokens)) {
      const r=runs[i];
      if (Array.from(r.children).some(e=>!["rPr","t","instrText","fldChar"].includes(e.localName)) ||
          (tokens[i].marker && child(r,"t"))) throw Error("쪽번호와 다른 내용이 섞여 있어 숨길 수 없습니다.");
      r.remove();count++;
    }
  }
  if (!child(root,"p")&&!child(root,"tbl")) add(root,"p");
  return count;
}

function shape(e:Element,tag:string,attrs:Record<string,string|number>={}) {
  const ns=tag.startsWith("wp:")?WP:tag.startsWith("pic:")?PIC:A;
  const el=e.appendChild(e.ownerDocument.createElementNS(ns,tag));
  for (const [k,value] of Object.entries(attrs)) el.setAttribute(k,String(value));
  return el;
}
function picture(p:Element,d:StoryDraft,id:string,serial:number) {
  const size={cx:Math.round(Number(d.width)*12700),cy:Math.round(Number(d.width)*12700*d.picture!.height/d.picture!.width)};
  const inline=shape(add(add(p,"r"),"drawing"),"wp:inline");
  shape(inline,"wp:extent",size);
  shape(inline,"wp:docPr",{id:serial,name:"Header "+serial,descr:d.cells[0]});
  const data=shape(shape(inline,"a:graphic"),"a:graphicData",{uri:PIC});
  const pic=shape(data,"pic:pic");
  const nv=shape(pic,"pic:nvPicPr");
  shape(nv,"pic:cNvPr",{id:serial,name:"Header "+serial});
  shape(nv,"pic:cNvPicPr");
  const fill=shape(pic,"pic:blipFill");
  shape(fill,"a:blip").setAttributeNS(R,"r:embed",id);
  shape(shape(fill,"a:stretch"),"a:fillRect");
  const props=shape(pic,"pic:spPr");
  const transform=shape(props,"a:xfrm");
  shape(transform,"a:off",{x:0,y:0});
  shape(transform,"a:ext",size);
  shape(shape(props,"a:prstGeom",{prst:"rect"}),"a:avLst");
}

export function appendStory(root:Element,d:StoryDraft,width:number,link:(type:string,target:string)=>string,
  media:()=>string,nextId:()=>number) {
  if (d.action==="table") {
    const table=add(root,"tbl"),props=add(table,"tblPr");
    add(props,"tblW",{type:"dxa",w:width});
    const borders=add(props,"tblBorders");
    for(const k of ["top","left","bottom","right","insideH","insideV"]) add(borders,k,{val:"single",sz:4,color:"808080"});
    const grid=add(table,"tblGrid"),row=add(table,"tr");
    d.cells.forEach((v,i)=>{
      const w=i===2?width-2*Math.floor(width/3):Math.floor(width/3);
      add(grid,"gridCol",{w});
      const cell=add(row,"tc");
      add(add(cell,"tcPr"),"tcW",{w,type:"dxa"});
      text(paragraph(cell,["left","center","right"][i]),v);
    });
    add(root,"p");
  } else if (d.action==="tabs") {
    const p=add(root,"p"),tabs=add(add(p,"pPr"),"tabs");
    add(tabs,"tab",{val:"center",pos:Math.round(width/2)});
    add(tabs,"tab",{val:"right",pos:width});
    d.cells.forEach((v,i)=>{if(i) add(add(p,"r"),"tab");text(p,v);});
  } else if (d.action==="link") {
    if (!safeLink(d.address)||!/^https?:\/\//i.test(d.address)) throw Error("안전한 HTTP 또는 HTTPS 주소를 입력하세요.");
    const anchor=d.link<0?add(paragraph(root,d.align),"hyperlink"):all(root,"hyperlink")[d.link];
    if (!anchor) throw Error("변경할 링크를 확인하세요.");
    anchor.removeAttributeNS(W,"anchor");
    anchor.setAttributeNS(R,"r:id",link("hyperlink",d.address));
    if (d.link<0) text(anchor,d.cells[0]);
  } else if (d.action==="image") {
    picture(paragraph(root,d.align),d,link("image",media()),nextId());
  } else if (d.action==="field") {
    const field=add(paragraph(root,d.align),"fldSimple",{instr:" "+d.field+" ",dirty:"true"});
    text(field,["TITLE","DATE"].includes(d.field)?"":"1");
  } else if (d.action==="text") text(paragraph(root,d.align),d.cells[0]);
}
