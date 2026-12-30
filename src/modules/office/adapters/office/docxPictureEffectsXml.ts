import {edgeKeys,emu,percent,plain,same,toneChanged,validate,type Effects} from "./docxPictureEffects";

const a="http://schemas.openxmlformats.org/drawingml/2006/main";
const pic="http://schemas.openxmlformats.org/drawingml/2006/picture";
const effectsOrder=["blur","fillOverlay","glow","innerShdw","outerShdw","prstShdw","reflection","softEdge"];
const modes=["grayscl","biLevel","duotone"];
const direct=(parent:Element|undefined,key:string)=>Array.from(parent?.children??[]).find(c=>c.namespaceURI===a&&c.localName===key);
const make=(parent:Element,key:string)=>parent.ownerDocument.createElementNS(a,"a:"+key);
const elems=(parent:Element|undefined,names:string[])=>Array.from(parent?.children??[]).filter(c=>c.namespaceURI===a&&names.includes(c.localName));
const flag=(e:Element,name:string)=>["1","true","on"].includes(e.getAttribute(name)??"");
function parts(container:Element) {
  const props=container.getElementsByTagNameNS(pic,"spPr")[0];
  const blip=direct(container.getElementsByTagNameNS(pic,"blipFill")[0],"blip");
  const list=direct(props,"effectLst");
  return {props,blip,list};
}
function ratio(e:Element|undefined,key:string) {
  const raw=e?.getAttribute(key)??"0";
  return raw.endsWith("%")?Number(raw.slice(0,-1)):Number(raw)/1000;
}

export function readEffects(container:Element) {
  const {props,blip,list}=parts(container);
  const d={...plain};
  const colors=elems(blip,modes),color=colors[0];
  const lum=direct(blip,"lum");
  let issue="";
  if (!blip||!props||direct(props,"effectDag")||colors.length>1||elems(blip,["lum"]).length>1||
      edgeKeys.some(k=>elems(list,[k]).length>1)) issue="복합 효과가 적용된 그림은 이 갤러리에서 변경할 수 없습니다.";
  if (Array.from(container.getElementsByTagNameNS(a,"picLocks")).some(e=>flag(e,"noSelect")))
    issue="선택이 제한된 그림입니다.";
  d.bright=ratio(lum,"bright");
  d.contrast=ratio(lum,"contrast");
  if (color) {
    d.mode=color.localName as Effects["mode"];
    if (d.mode==="biLevel") d.threshold=ratio(color,"thresh");
    if (d.mode==="duotone") {
      const pair=elems(color,["srgbClr"]);
      if (pair.length!==2||pair.some(c=>c.children.length)) issue="테마 색이나 색 변환이 있는 두 색 효과는 변경할 수 없습니다.";
      else {
        d.dark="#"+pair[0].getAttribute("val")?.toLowerCase();
        d.light="#"+pair[1].getAttribute("val")?.toLowerCase();
      }
    }
  }
  for (const key of edgeKeys) {
    const el=direct(list,key);
    if (el) d[key]=Number(el.getAttribute(key.endsWith("Shdw")?"blurRad":"rad")??0)/12700;
  }
  try {validate(d);} catch (err) {issue=(err as Error).message;}
  return {initial:d,issue};
}

function rgb(parent:Element,value:string,opacity?:number) {
  const c=parent.appendChild(make(parent,"srgbClr"));
  c.setAttribute("val",value.slice(1).toUpperCase());
  if (opacity!==undefined) c.appendChild(make(c,"alpha")).setAttribute("val",String(percent(opacity)));
}

export function applyEffects(container:Element,d:Effects) {
  const {initial:before,issue}=readEffects(container);
  const {props,blip,list}=parts(container);
  if (issue||!blip||!props) throw Error(issue||"지원하는 본문 그림을 선택하세요.");
  validate(d);
  if (same(before,d)) throw Error("그림 효과를 변경하세요.");
  const oldColor=elems(blip,modes)[0];
  if (percent(before.bright)!==percent(d.bright)||percent(before.contrast)!==percent(d.contrast)) {
    const lum=direct(blip,"lum")??make(blip,"lum");
    if (!percent(d.bright)&&!percent(d.contrast)) lum.remove();
    else {
      lum.setAttribute("bright",String(percent(d.bright)));
      lum.setAttribute("contrast",String(percent(d.contrast)));
      if (!lum.parentNode) blip.insertBefore(lum,oldColor??direct(blip,"extLst")??null);
    }
  }
  if (toneChanged(before,d)) {
    if (d.mode==="original") oldColor?.remove();
    else {
      const node=make(blip,d.mode);
      if (d.mode==="biLevel") node.setAttribute("thresh",String(percent(d.threshold)));
      if (d.mode==="duotone") {rgb(node,d.dark);rgb(node,d.light);}
      if (oldColor) oldColor.replaceWith(node);
      else blip.insertBefore(node,direct(blip,"extLst")??null);
    }
  }

  // Preserve unrelated effects and existing shadow color, angle, distance and transformations.
  const target=list??make(props,"effectLst");
  for (const key of edgeKeys) {
    const n=d[key],old=direct(target,key);
    if (n===null) {old?.remove();continue;}
    if (old&&before[key]!==null&&emu(before[key])===emu(n)) continue;
    const node=old??make(target,key);
    const shadow=key.endsWith("Shdw");
    node.setAttribute(shadow?"blurRad":"rad",String(emu(n)));
    if (!old) {
      if (shadow) {
        node.setAttribute("dist",String(emu(key==="innerShdw"?3:4)));
        node.setAttribute("dir","2700000");
        rgb(node,"#0f172a",55);
      } else if (key==="glow") rgb(node,"#38bdf8",75);
      const after=effectsOrder.slice(effectsOrder.indexOf(key)+1);
      target.insertBefore(node,elems(target,after)[0]??null);
    }
  }
  if (!list&&target.children.length) {
    props.insertBefore(target,elems(props,["scene3d","sp3d","extLst"])[0]??null);
  } else if (list&&!list.children.length&&edgeKeys.some(k=>before[k]!==null)) list.remove();
}
