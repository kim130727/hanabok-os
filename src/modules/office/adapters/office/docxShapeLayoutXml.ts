import {W} from "./docxTableXml";
import {align,bounds,heights,project,reorder,type Action,type Rect} from "./docxShapeLayout";

const wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const a="http://schemas.openxmlformats.org/drawingml/2006/main";
const wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
const ns={a,wp,wps,wpg,w:W};
const direct=(e:Element|undefined,uri:string,name:string)=>Array.from(e?.children??[]).find(c=>c.namespaceURI===uri&&c.localName===name);
const attr=(e:Element|undefined,k:string)=>e?.getAttribute(k)??"";
const yes=(e:Element|undefined,k:string)=>["1","on","true"].includes(attr(e,k));
const num=(e:Element|undefined,k:string)=>Number(attr(e,k)||NaN);
const make=(e:Element,p:keyof typeof ns,k:string)=>e.ownerDocument.createElementNS(ns[p],p+":"+k);
const set=(e:Element,values:Record<string,number|string>)=>{
  for(const [k,v] of Object.entries(values)) e.setAttribute(k,String(v));
  return e;
};
function dataOf(e:Element) {return direct(direct(e,a,"graphic"),a,"graphicData");}
function transform(shape:Element) {
  return direct(direct(shape,wps,"spPr")??direct(shape,wpg,"grpSpPr"),a,"xfrm");
}
function rect(xf:Element|undefined,child=false):Rect {
  const off=direct(xf,a,child?"chOff":"off"),ext=direct(xf,a,child?"chExt":"ext");
  return {x:num(off,"x"),y:num(off,"y"),w:num(ext,"cx"),h:num(ext,"cy")};
}
function setRect(xf:Element,r:Rect) {
  set(direct(xf,a,"off")!,{x:r.x,y:r.y});
  set(direct(xf,a,"ext")!,{cx:r.w,cy:r.h});
}
function axis(e:Element,key:string) {
  const pos=direct(e,wp,key);
  const value=direct(pos,wp,"posOffset")?.textContent?.trim();
  return {base:attr(pos,"relativeFrom"),value:value&&pos?.children.length===1?Number(value):NaN};
}
function move(e:Element,x:number,y:number) {
  direct(direct(e,wp,"positionH"),wp,"posOffset")!.textContent=String(x);
  direct(direct(e,wp,"positionV"),wp,"posOffset")!.textContent=String(y);
}
function hasLinks(shape:Element) {
  return !!direct(shape,wps,"linkedTxbx")||!!direct(shape,wps,"txbx")?.hasAttribute("id");
}
function locked(e:Element) {
  return yes(e,"locked")||Array.from(e.getElementsByTagNameNS(a,"*")).some(c=>
    c.localName.endsWith("Locks")&&["noSelect","noMove","noGrp","noUngrp"].some(k=>yes(c,k)));
}
function info(e:Element,paragraphs:Map<Element,number>) {
  const drawing=e.parentElement!,run=drawing.parentElement!,p=run?.parentElement;
  const paragraph=p?paragraphs.get(p):undefined;
  const props=direct(e,wp,"docPr"),extent=direct(e,wp,"extent"),data=dataOf(e);
  const group=direct(data,wpg,"wgp"),shape=direct(data,wps,"wsp");
  const id=num(props,"id"),z=num(e,"relativeHeight");
  const name=attr(props,"name")||"도형 "+id;
  const h=axis(e,"positionH"),v=axis(e,"positionV");
  const box={x:h.value,y:v.value,w:num(extent,"cx"),h:num(extent,"cy")};
  const plane=yes(e,"behindDoc");
  const scope=[paragraph,h.base,v.base,plane].join("/");
  const members=group?Array.from(group.children).filter(c=>c.namespaceURI===wps&&c.localName==="wsp"):[];
  const kind=group?"그룹":attr(direct(direct(shape,wps,"spPr"),a,"prstGeom"),"prst")||"자유형";
  let issue="";
  if (!shape&&!group) issue="다른 부동 개체";
  else if (paragraph===undefined||run?.namespaceURI!==W||run.localName!=="r"||drawing.namespaceURI!==W||
      drawing.localName!=="drawing"||drawing.children.length!==1) issue="본문의 독립 도형만 지원합니다.";
  else if (locked(e)) issue="잠금 또는 편집 제한";
  else if (!props||!Number.isSafeInteger(id)||id<0||id>4294967295||!Number.isSafeInteger(z)||z<0||z>4294967295||
    !h.base||!v.base||yes(e,"simplePos")||!Object.values(box).every(Number.isSafeInteger)||
    box.w<0||box.h<0||(!box.w&&!box.h)||Math.max(box.w,box.h)>2147483647||
    [box.x,box.y].some(n=>n< -2147483648||n>2147483647)) issue="지원하지 않는 좌표 방식";
  return {e,id,z,name,plane,scope,box,kind,shape,group,members,issue,paragraph};
}
type Layer=ReturnType<typeof info>;
function stack(root:Element) {
  const paragraphs=new Map(Array.from(root.children).filter(c=>c.namespaceURI===W&&c.localName==="p").map((p,i)=>[p,i]));
  const layers=Array.from(root.getElementsByTagNameNS(wp,"anchor"),e=>info(e,paragraphs));
  const seen=new Map<number,Layer>();
  for(const row of layers) {
    const other=seen.get(row.id);
    if(other) other.issue=row.issue="중복된 도형 번호";
    seen.set(row.id,row);
  }
  return layers.sort((x,y)=>Number(y.plane)-Number(x.plane)||x.z-y.z);
}
function nextId(root:Element,reserved:Set<number>) {
  const used=new Set(Array.from(root.getElementsByTagNameNS("*","*"))
    .filter(e=>e.localName==="docPr"||e.localName==="cNvPr").map(e=>num(e,"id")));
  let id=1;
  while (used.has(id)||reserved.has(id)) id++;
  return id;
}
function identity(source:Element,target:Element) {
  for(const attr of Array.from(source.attributes)) if (attr.namespaceURI!=="http://www.w3.org/2000/xmlns/")
    target.setAttributeNS(attr.namespaceURI,attr.name,attr.value);
  for(const node of Array.from(source.childNodes)) target.appendChild(node.cloneNode(true));
  return target;
}
// One group has one wrap mode and one set of distances. Reject incompatible anchors.
function wrapSettings(anchor:Element) {
  const wrap=direct(anchor,wp,"wrapSquare")??direct(anchor,wp,"wrapNone");
  if (!wrap||anchor.getElementsByTagNameNS("*","sizeRelH").length||anchor.getElementsByTagNameNS("*","sizeRelV").length)
    throw Error("고정 크기와 사각형 또는 없음 감싸기를 사용하는 도형만 지원합니다.");
  const options=["distL","distT","distR","distB","layoutInCell","allowOverlap","hidden"];
  const xml=new XMLSerializer();
  return JSON.stringify([options.map(k=>attr(anchor,k)),xml.serializeToString(wrap),
    ...["effectExtent","cNvGraphicFramePr"].map(k=>{
      const part=direct(anchor,wp,k);
      return part?xml.serializeToString(part):"";
    })]);
}
function groupShapes(root:Element,rows:Layer[],reserved:Set<number>) {
  const area=bounds(rows.map(r=>r.box)),last=rows[rows.length-1];
  if (!area.w||!area.h||Math.max(area.w,area.h)>2147483647) throw Error("그룹의 너비와 높이를 확인하세요.");
  const id=nextId(root,reserved),anchor=last.e;
  const settings=wrapSettings(anchor);
  const group=make(anchor,"wpg","wgp");
  group.appendChild(make(group,"wpg","cNvGrpSpPr"));
  const props=group.appendChild(make(group,"wpg","grpSpPr"));
  const xf=props.appendChild(make(props,"a","xfrm"));
  for (const k of ["off","ext","chOff","chExt"]) {
    const node=xf.appendChild(make(xf,"a",k));
    if(k.endsWith("ff")) set(node,{x:0,y:0}); else set(node,{cx:area.w,cy:area.h});
  }
  for (const row of rows) {
    const shape=row.shape;
    if (!shape||hasLinks(shape)||direct(shape,wps,"cNvPr")) throw Error("그룹이나 연결된 텍스트 상자는 다시 묶을 수 없습니다.");
    const xfrm=transform(shape);
    if (!xfrm||!direct(xfrm,a,"off")||!direct(xfrm,a,"ext"))
      throw Error("도형의 위치와 크기를 확인하세요.");
    if (wrapSettings(row.e)!==settings)
      throw Error("감싸기와 배치 설정이 같은 도형만 묶을 수 있습니다.");
    const child=shape.cloneNode(true) as Element;
    const meta=identity(direct(row.e,wp,"docPr")!,make(child,"wps","cNvPr"));
    child.insertBefore(meta,child.firstChild);
    setRect(transform(child)!,{...row.box,x:row.box.x-area.x,y:row.box.y-area.y});
    group.appendChild(child);
    if (row!==last) row.e.parentElement!.remove();
  }
  const data=dataOf(anchor)!;
  data.setAttribute("uri",wpg);
  data.replaceChildren(group);
  direct(anchor,wp,"docPr")!.replaceWith(set(make(anchor,"wp","docPr"),{id,name:"그룹 "+id}));
  move(anchor,area.x,area.y);
  set(direct(anchor,wp,"extent")!,{cx:area.w,cy:area.h});
  return [id];
}

function ungroup(row:Layer) {
  const group=row.group,xf=group&&transform(group);
  if (!group||!xf||!row.members.length||yes(xf,"flipH")||yes(xf,"flipV")||Number(attr(xf,"rot"))||
      Array.from(group.children).some(e=>!row.members.includes(e)&&
        !(e.namespaceURI===wpg&&["cNvGrpSpPr","grpSpPr"].includes(e.localName)))||
      Array.from(direct(group,wpg,"grpSpPr")!.children).some(c=>c!==xf))
    throw Error("중첩·회전·효과가 없는 도형 그룹만 해제할 수 있습니다.");
  wrapSettings(row.e);
  const space=rect(xf,true),drawing=row.e.parentElement!;
  // Clone just the empty anchor when expanding a group with many children.
  dataOf(row.e)!.replaceChildren();
  const restored:Element[]=[];
  for (const shape of row.members) {
    const meta=direct(shape,wps,"cNvPr"),xfrm=transform(shape);
    if (!meta||!xfrm||hasLinks(shape)||!Number.isSafeInteger(num(meta,"id")))
      throw Error("구성 도형의 번호, 연결과 위치를 확인하세요.");
    const position=project(row.box,space,rect(xfrm));
    const element=drawing.cloneNode(true) as Element;
    const anchor=direct(element,wp,"anchor")!;
    for (const k of ["anchorId","editId"]) anchor.removeAttributeNS("http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",k);
    move(anchor,position.x,position.y);
    set(direct(anchor,wp,"extent")!,{cx:position.w,cy:position.h});
    direct(anchor,wp,"docPr")!.replaceWith(identity(meta,make(anchor,"wp","docPr")));
    const data=dataOf(anchor)!;
    data.setAttribute("uri",wps);
    const child=shape.cloneNode(true) as Element;
    direct(child,wps,"cNvPr")!.remove();
    setRect(transform(child)!,{...position,x:0,y:0});
    data.replaceChildren(child);
    drawing.before(element);
    restored.push(anchor);
  }
  drawing.remove();
  return restored;
}

function apply(root:Element,ids:number[],action:Action,reserved:Set<number>) {
  const layers=stack(root),wanted=new Set(ids),rows=layers.filter(r=>wanted.has(r.id));
  const first=rows[0],last=rows[rows.length-1];
  if (!first||rows.length!==wanted.size||rows.some(r=>r.issue)) throw Error("편집 가능한 도형을 선택하세요.");
  if (rows.some(r=>r.plane!==first.plane)) throw Error("글 앞과 글 뒤 도형은 함께 배열할 수 없습니다.");
  const plane=layers.filter(r=>r.plane===first.plane);
  const start=plane.indexOf(first),end=plane.indexOf(last);
  const order=action==="forward"||action==="backward"||action==="front"||action==="back";
  if (!order&&action!=="ungroup") {
    if (rows.length<2) throw Error("도형을 두 개 이상 선택하세요.");
    if (rows.some(r=>r.scope!==first.scope)) throw Error("기준 문단과 좌표 기준이 같은 도형을 선택하세요.");
  }
  if (action==="group") {
    if (end-start+1!==rows.length) throw Error("그룹화하려면 쌓임 순서가 연속된 도형을 고르세요.");
    return groupShapes(root,rows,reserved);
  }
  if (action==="ungroup"||order) {
    let low=start,high=end;
    while (low>0&&!plane[low-1].issue) low--;
    while (high+1<plane.length&&!plane[high+1].issue) high++;
    const block=plane.slice(low,high+1);
    if (block.some(r=>r.issue)) throw Error("잠긴 도형이나 다른 개체를 가로질러 이동할 수 없습니다.");
    const z=block.map(r=>r.z),nodes=block.map(r=>r.e);
    let ordered:Element[],result=ids;
    if (action==="ungroup") {
      if (rows.length!==1||!first.group) throw Error("그룹 하나를 선택하세요.");
      const restored=ungroup(first);
      nodes.splice(start-low,1,...restored);
      z.splice(start-low,1,...restored.map(()=>first.z));
      result=restored.map(e=>num(direct(e,wp,"docPr"),"id"));
      const used=new Set(Array.from(root.getElementsByTagNameNS(wp,"docPr"))
        .filter(e=>!restored.includes(e.parentElement!)).map(e=>num(e,"id")));
      if (result.some(id=>id<0||id>4294967295||used.has(id)||reserved.has(id))||new Set(result).size!==result.length)
        throw Error("다른 도형과 번호가 겹쳐 그룹을 해제할 수 없습니다.");
      ordered=nodes;
    } else {
      ordered=reorder(nodes,new Set(rows.map(r=>r.e)),action);
      if (ordered.every((e,i)=>e===nodes[i])) throw Error("현재 순서에서 더 이동할 수 없습니다.");
    }
    const slots=heights(z,plane[low-1]?.z,plane[high+1]?.z);
    ordered.forEach((e,i)=>set(e,{relativeHeight:slots[i]}));
    return result;
  }
  const area=bounds(rows.map(r=>r.box));
  let changed=false;
  for (const row of rows) {
    const {x,y}=align(row.box,area,action);
    if (x===row.box.x&&y===row.box.y) continue;
    move(row.e,x,y);
    changed=true;
  }
  if (!changed) throw Error("이미 선택한 기준으로 정렬되어 있습니다.");
  return ids;
}

export function arrangement(root:Element,reserved:Set<number>,selection:number[]=[]):Arrangement {
  const items=stack(root).filter(row=>row.shape||row.group).map(({id,name,box,kind,scope,issue,paragraph,plane,members})=>({
    id,name,box,kind,scope,issue,paragraph,plane,count:members.length,
  })).reverse();
  return {
    items,selection,
    step(ids:number[],op:Action) {
      const next=root.cloneNode(true) as Element;
      return arrangement(next,reserved,apply(next,ids,op,reserved));
    },
    write(target:Element) {
      target.replaceWith(target.ownerDocument.importNode(root,true));
    }
  };
}
export type Item={id:number;name:string;box:Rect;kind:string;scope:string;issue:string;paragraph:number|undefined;plane:boolean;count:number};
export type Arrangement={items:Item[];selection:number[];step:(ids:number[],op:Action)=>Arrangement;write:(target:Element)=>void};
