const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main",part="word/document.xml";
const children=(p:Element|undefined,k:string)=>Array.from(p?.children??[]).filter(c=>c.namespaceURI===W&&c.localName===k);
const child=(p:Element|undefined,k:string)=>children(p,k)[0];
const attr=(p:Element|undefined,k:string)=>p?.getAttributeNS(W,k)??"";
const set=(e:Element,k:string,v:string|number)=>e.setAttributeNS(W,"w:"+k,String(v));
const val=(p:Element|undefined,k:string)=>attr(child(p,k),"val");
const on=(e?:Element)=>!!e&&!["0","off","false"].includes(attr(e,"val"));
const count=(p:Element|undefined,k:string,n:number)=>Number(attr(p,k)||n);
const text=(p:Element)=>Array.from(p.getElementsByTagNameNS(W,"t"),n=>n.textContent).join("");
const orders:Record<string,string[]>={
  tbl:"tblPr tblGrid tr".split(" "),
  tblPr:"tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange".split(" "),
  tr:["tblPrEx","trPr","tc"],
  trPr:"cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange".split(" "),
  tc:["tcPr","p","tbl"],
  tcBorders:"top left start bottom right end insideH insideV tl2br tr2bl".split(" "),
  tcPr:"cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange".split(" ")
};
function ensure(parent:Element,key:string) {
  const old=child(parent,key);
  if (old) return old;
  const order=orders[parent.localName];
  const after=Array.from(parent.children).find(e=>{
    const rank=order.indexOf(e.localName);
    return rank<0||rank>order.indexOf(key);
  });
  return parent.insertBefore(parent.ownerDocument.createElementNS(W,"w:"+key),after??null);
}

export {W,part,children,child,attr,val,set,on,count,text,ensure};
