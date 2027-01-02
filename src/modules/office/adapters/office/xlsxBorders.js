import {attributes} from "./xlsxDimensions.js";

const order=["start","end","left","right","top","bottom","diagonal","vertical","horizontal"];
const sides=["left","right","top","bottom"];
const directions=["diagonalDown","diagonalUp"];
const enabled=(node,key)=>["1","true"].includes(node?.attrs[key]);
const raw=(xml,n)=>xml.slice(n.start,n.end);
const tag=(xml,n)=>xml.slice(n.start,n.tagEnd);

export function collectDetail(n,p) {
  if (!p || p.uri!==n.uri) return;
  if (p.name==="border" && order.includes(n.name)) (p.edges??=[]).push(n);
  if (n.name==="color" && order.includes(p.name)) p.color=n.attrs;
  if (p.name==="xf" && n.name==="alignment") p.alignment=n;
}

export function inspectDetail(xf,border) {
  const edges={};
  for (const edge of border?.edges??[]) {
    const style=edge.attrs.style;
    if (!style || style==="none") continue;
    const {rgb,theme,tint}=edge.color??{};
    const brush={style};
    if (rgb) brush.rgb="#"+rgb.slice(-6);
    if (theme!==undefined) brush.theme=Number(theme);
    if (tint!==undefined) brush.tint=Number(tint);
    if (edge.name==="diagonal") {
      for (const key of directions) if (enabled(border,key)) edges[key]=brush;
    } else if (sides.includes(edge.name)) edges[edge.name]=brush;
  }
  const {textRotation,vertical="bottom",horizontal="general",readingOrder="0"}=xf.alignment?.attrs??{};
  const angle=Number(textRotation??0);
  return {edges,vertical,horizontal,readingOrder:Number(readingOrder),shrinkToFit:enabled(xf.alignment,"shrinkToFit"),rotation:angle>90 && angle<=180?90-angle:angle};
}

function validate(brush,theme) {
  if (brush===null) return;
  if (!["double","thick","thin","dotted"].includes(brush?.style)) throw Error("선 종류를 확인하세요.");
  if (brush.rgb!==undefined && (typeof brush.rgb!=="string" || !/^#[0-9a-f]{6}$/i.test(brush.rgb)))
    throw Error("RGB 선 색을 확인하세요.");
  if (brush.theme!==undefined && (brush.rgb!==undefined || !Number.isInteger(brush.theme) || !theme.colors[brush.theme]))
    throw Error("테마 선 색을 확인하세요.");
}

export function detailPatch({edges={},rotation,vertical,horizontal,shrinkToFit,readingOrder},theme) {
  const alignment={};
  if (horizontal!==undefined) {
    if (!["general","centerContinuous","justify","distributed"].includes(horizontal)) throw Error("가로 맞춤을 확인하세요.");
    alignment.horizontal=horizontal;
  }
  if (readingOrder!==undefined) {
    if (![0,1,2].includes(readingOrder)) throw Error("읽기 방향을 확인하세요.");
    alignment.readingOrder=readingOrder;
  }
  if (shrinkToFit!==undefined) {
    if (typeof shrinkToFit!=="boolean") throw Error("축소 맞춤을 확인하세요.");
    alignment.shrinkToFit=Number(shrinkToFit);
    if (shrinkToFit) alignment.wrapText=0;
  }
  if (rotation!==undefined) {
    if (!Number.isInteger(rotation) || (rotation!==255 && Math.abs(rotation)>90))
      throw Error("텍스트 각도는 -90~90 사이의 정수로 입력하세요.");
    alignment.textRotation=rotation<0?90-rotation:rotation;
  }
  if (vertical!==undefined) {
    if (!["top","center","bottom","distributed"].includes(vertical)) throw Error("세로 위치를 확인하세요.");
    alignment.vertical=vertical;
  }
  for (const [key,brush] of Object.entries(edges)) {
    if (!sides.includes(key) && !directions.includes(key)) throw Error("테두리 위치를 확인하세요.");
    validate(brush,theme);
  }
  const {diagonalDown:a,diagonalUp:b}=edges;
  if (a && b && (a.style!==b.style || a.rgb!==b.rgb || a.theme!==b.theme))
    throw Error("두 대각선은 선 종류와 색을 공유합니다.");
  return {edges:Object.keys(edges).length?edges:null,alignment:Object.keys(alignment).length?alignment:null};
}

function line(prefix,name,brush) {
  const open="<"+prefix+name;
  if (!brush) return open+"/>";
  const color=brush.rgb?'rgb="FF'+brush.rgb.slice(1).toUpperCase()+'"':
    brush.theme!==undefined?'theme="'+brush.theme+'"':'auto="1"';
  return open+' style="'+brush.style+'"><'+prefix+"color "+color+"/></"+prefix+name+">";
}

export function borderXml(xml,border,edges) {
  const flags={},changes={};
  for (const key of sides) if (Object.hasOwn(edges,key)) changes[key]=edges[key];
  // Both directions use the same diagonal child. Removing one must retain
  // the existing line and color when the other direction is still enabled.
  for (const key of directions) if (Object.hasOwn(edges,key)) flags[key]=edges[key]?1:null;
  const brush=edges.diagonalDown||edges.diagonalUp;
  if (brush) changes.diagonal=brush;
  else if (Object.keys(flags).length && !directions.some(k=>!Object.hasOwn(flags,k)&&enabled(border,k)))
    changes.diagonal=null;

  const open=attributes(tag(xml,border),flags);
  const end=open.endsWith("/>")?border.tagEnd:xml.lastIndexOf("</",border.end-1);
  let at=border.tagEnd,body="";
  // Insert missing sides in schema order without rebuilding unrelated edges.
  for (const name of order) {
    const edge=border.edges?.find(e=>e.name===name);
    if (edge) {
      if (edge.start<at) throw Error("테두리 요소 순서를 확인하세요.");
      body+=xml.slice(at,edge.start);
      at=edge.end;
    }
    if (Object.hasOwn(changes,name)) body+=line(border.prefix,name,changes[name]);
    else if (edge) body+=raw(xml,edge);
  }
  return open.replace(/\/>$/,">")+body+xml.slice(at,end)+"</"+border.prefix+"border>";
}

export function xfXml(xml,xf,patch,alignment) {
  const open=attributes(tag(xml,xf),patch);
  if (!alignment) return open+xml.slice(xf.tagEnd,xf.end);
  const node=xf.alignment;
  if (node) return open+xml.slice(xf.tagEnd,node.start)+attributes(tag(xml,node),alignment)+xml.slice(node.tagEnd,xf.end);
  const child=attributes("<"+xf.prefix+"alignment/>",alignment);
  return open.endsWith("/>")?open.slice(0,-2)+">"+child+"</"+xf.prefix+"xf>":open+child+xml.slice(xf.tagEnd,xf.end);
}
