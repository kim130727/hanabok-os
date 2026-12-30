import {useEffect,useRef} from "react";
import {recolor,type Effects} from "../adapters/office/docxPictureEffects";
import {cropUnits,type Format} from "../adapters/office/docxPictureFormat";

function paint(canvas:HTMLCanvasElement,image:HTMLImageElement,d:Effects,format:Format,ratio:number) {
  const ctx=canvas.getContext("2d")!;
  const w=Math.max(1,Math.round(Math.min(226,130*ratio))),h=Math.min(130,Math.max(1,Math.round(w/ratio)));
  const x=(canvas.width-w)/2,y=(canvas.height-h)/2;
  const layer=document.createElement("canvas");
  layer.width=w;layer.height=h;
  const g=layer.getContext("2d")!;
  const {l,r,t,b}=cropUnits(format.crop);
  const sx=image.naturalWidth/100000,sy=image.naturalHeight/100000;
  g.translate(format.flipH?w:0,format.flipV?layer.height:0);
  g.scale(format.flipH?-1:1,format.flipV?-1:1);
  g.drawImage(image,sx*l,sy*t,sx*(100000-l-r),sy*(100000-t-b),0,0,w,layer.height);
  const pixels=g.getImageData(0,0,w,layer.height);
  recolor(pixels.data,d);
  // Illustrate soft edges and the top-left inner shadow on the picture frame.
  for (let j=0;j<layer.height;j++) for (let i=0;i<w;i++) {
    const k=(j*w+i)*4;
    if (d.innerShdw!==null) {
      const alpha=Math.min(1,Math.min(i,j)/(d.innerShdw+4));
      for (let c=0;c<3;c++) pixels.data[k+c]*=0.45+0.55*alpha;
    }
    if (d.softEdge) pixels.data[k+3]*=Math.min(1,Math.min(i,j,w-1-i,layer.height-1-j)/d.softEdge);
  }
  g.putImageData(pixels,0,0);
  ctx.clearRect(0,0,canvas.width,canvas.height);
  function shadow(color:string,offset:number,radius:number) {
    ctx.save();
    ctx.shadowColor=color;
    ctx.shadowOffsetX=canvas.width+offset;ctx.shadowOffsetY=offset;
    ctx.shadowBlur=Math.min(50,radius*1.6);
    ctx.drawImage(layer,x-canvas.width,y);
    ctx.restore();
  }
  if (d.glow!==null) shadow("rgba(14,165,233,.96)",0,d.glow);
  if (d.outerShdw!==null) shadow("rgba(15,23,42,.6)",5,d.outerShdw);
  ctx.drawImage(layer,x,y);
}

export function PictureSample({image,effects,format,ratio,small=false}:{
  image:HTMLImageElement;effects:Effects;format:Format;ratio:number;small?:boolean;
}) {
  const ref=useRef<HTMLCanvasElement>(null);
  useEffect(()=>{paint(ref.current!,image,effects,format,ratio);},[image,effects,format,ratio]);
  return <canvas width={300} height={184} ref={ref} aria-hidden="true"
    className={small?"mx-auto block w-full max-w-20":"mx-auto block w-full max-w-[18rem]"}/>;
}
