import type {UnderlineRange,UnderlineStyle} from "./docxUnderline";
import {selectedRuns,W} from "./docxRunCopy";

export function selectedUnderlines(bytes:Uint8Array, range:UnderlineRange) {
  const source=selectedRuns(bytes,range);
  const spans=source.spans.map(({run})=>{
    const u=run.getElementsByTagNameNS(W,"u")[0];
    const style=u ? u.getAttributeNS(W,"val") ?? "single" : "none";
    const color=u?.getAttributeNS(W,"themeColor") ?? u?.getAttributeNS(W,"color") ?? "";
    return {style,color};
  });
  const mixed=spans.some(s=>s.style!==spans[0].style || s.color!==spans[0].color);
  return {mixed,style:spans[0].style,color:spans[0].color,createCopy(format?:UnderlineStyle,theme?:string) {
    return source.createCopy(props=>{
      const xml=props.ownerDocument;
      let u=props.getElementsByTagNameNS(W,"u")[0];
      if (!u) {
        u=xml.createElementNS(W,"w:u");
        const later="effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");
        props.insertBefore(u,Array.from(props.children).find(e=>later.includes(e.localName))??null);
      }
      const style=u.getAttributeNS(W,"val") ?? "single";
      u.setAttributeNS(W,"w:val",format ?? (style==="none"?"single":style));
      if (theme) {
        for (const key of ["color","themeTint","themeShade"]) u.removeAttributeNS(W,key);
        u.setAttributeNS(W,"w:themeColor",theme);
      }
    });
  }};
}
