import {typographySource} from "./typographyCopy";
import {selectedRuns,W} from "./docxRunCopy";
import type {UnderlineRange} from "./docxUnderline";
import {scripts,fontAliases,complexSize,fontChange,type FontSettings} from "./docxScriptFonts";

const A="http://schemas.openxmlformats.org/drawingml/2006/main";
const order="rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");
function property(props:Element,key:string) {
  const nodes=Array.from(props.children).filter(el=>el.namespaceURI===W);
  const existing=nodes.find(el=>el.localName===key);
  if (existing) return existing;
  const el=props.ownerDocument.createElementNS(W,"w:"+key);
  props.insertBefore(el,nodes.find(n=>order.indexOf(n.localName)>order.indexOf(key))??null);
  return el;
}

function optionalXml(data:Uint8Array|null) {
  if (!data) return;
  const source=new TextDecoder().decode(data);
  if (!source.includes("<!DOCTYPE")) return new DOMParser().parseFromString(source,"application/xml");
}

export function scriptFontSource(bytes:Uint8Array,range:UnderlineRange) {
  const source=selectedRuns(bytes,range);
  const aliases=new Map(Object.entries(fontAliases));
  const table=optionalXml(source.zip.readEntryBytes("word/fontTable.xml"));
  for (const font of Array.from(table?.getElementsByTagNameNS(W,"font")??[])) {
    const name=font.getAttributeNS(W,"name");
    const alt=font.getElementsByTagNameNS(W,"altName")[0]?.getAttributeNS(W,"val");
    if (name && alt) aliases.set(alt,name);
  }
  const theme=optionalXml(source.zip.readEntryBytes("word/theme/theme1.xml"));
  const themeNames=new Map<string,string>();
  for (const mode of ["major","minor"]) {
    const group=theme?.getElementsByTagNameNS(A,mode+"Font")[0];
    if (!group) continue;
    for (const slot of scripts) {
      const kind=slot.key==="eastAsia"?"ea":slot.key==="cs"?"cs":"latin";
      const name=group.getElementsByTagNameNS(A,kind)[0]?.getAttribute("typeface") ||
        Array.from(group.getElementsByTagNameNS(A,"font")).find(n=>n.getAttribute("script")===(kind==="ea"?"Hang":"Arab"))?.getAttribute("typeface");
      if (name) themeNames.set(mode+slot.suffix,name);
    }
  }
  const common=(read:(run:Element)=>string)=>{
    const values=new Set(source.spans.map(s=>read(s.run)));
    return values.size===1 ? [...values][0] : "혼합";
  };
  const current=scripts.map(slot=>common(run=>{
    const fonts=run.getElementsByTagNameNS(W,"rFonts")[0];
    return fonts?.getAttributeNS(W,slot.theme)||fonts?.getAttributeNS(W,slot.key)||"상속";
  }));
  const complex=["szCs","bCs","iCs"].map(key=>common(run=>{
    const el=run.getElementsByTagNameNS(W,key)[0];
    if (!el) return "상속";
    const value=el.getAttributeNS(W,"val")??"1";
    return key==="szCs"?Number(value)/2+"pt":["false","off","0"].includes(value)?"해제":"설정";
  }));
  return {aliases,themeNames,current,complex,typography:typographySource(source,property),atCaret:range.start===range.end,
    text:source.spans.map(s=>s.text.slice(s.start,s.end)).join(""),
    createCopy(settings:FontSettings) {
      const changes=scripts.map(slot=>fontChange(slot,settings[slot.key],aliases));
      const size=settings.size && complexSize(settings.size);
      return source.createCopy(props=>{
        for (const change of changes) {
          if (!change) continue;
          const fonts=property(props,"rFonts");
          fonts.removeAttributeNS(W,change.remove);
          fonts.setAttributeNS(W,"w:"+change.set,change.value);
        }
        for (const [key,value] of [["szCs",size],["bCs",settings.bold],["iCs",settings.italic]]) {
          if (value) property(props,key).setAttributeNS(W,"w:val",value);
        }
      });
    }};
}
