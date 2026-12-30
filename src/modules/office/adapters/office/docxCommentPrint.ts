import type {CommentItem} from "./docxComments";
import {pagePng} from "./docxLinePrint";

// Use the same rendered body pages as the line-number print path. Comments
// are a separate appendix so that private discussion can be left out.
export async function commentPdf(root:HTMLElement,total:number,items:CommentItem[],signal:AbortSignal) {
  const mirrors=Array.from(root.querySelectorAll<HTMLElement>(".canvas-page .layout-page-mirror"))
    .sort((a,b)=>Number(a.dataset.pageIndex)-Number(b.dataset.pageIndex));
  if (!total||mirrors.length!==total) throw Error("모든 쪽이 표시된 뒤 다시 시도하세요.");
  const {PDFDocument}=await import("pdf-lib");
  const pdf=await PDFDocument.create();
  for (const [index,mirror] of mirrors.entries()) {
    signal.throwIfAborted();
    const paper=mirror.closest(".canvas-page");
    const canvas=paper?.querySelector<HTMLCanvasElement>("canvas[data-page-index]");
    const width=parseFloat(mirror.style.width)*0.75,height=parseFloat(mirror.style.height)*0.75;
    if (!canvas||!width||!height||Number(canvas.dataset.pageIndex)!==index||Number(mirror.dataset.pageIndex)!==index)
      throw Error("인쇄할 본문 쪽을 확인할 수 없습니다.");
    const overlay=paper?.querySelector<HTMLCanvasElement>("canvas[data-hb-oblique]")??null;
    const image=await pdf.embedPng(await pagePng({width,height,canvas,overlay}));
    await image.embed();
    pdf.addPage([width,height]).drawImage(image,{x:0,y:0,width,height});
  }
  await appendComments(pdf,items,signal);
  return pdf.save();
}

export async function appendComments(pdf:import("pdf-lib").PDFDocument,items:CommentItem[],signal:AbortSignal) {
  if (items.length) {
    const sheet=document.createElement("canvas");
    sheet.width=1190;sheet.height=1684;
    const ctx=sheet.getContext("2d");
    if (!ctx) throw Error("댓글 인쇄 영역을 만들 수 없습니다.");
    let y=0;
    function begin() {
      ctx!.fillStyle="white";ctx!.fillRect(0,0,1190,1684);
      ctx!.fillStyle="#183668";ctx!.font="bold 34px sans-serif";ctx!.fillText("댓글 목록",84,100);
      ctx!.font="24px sans-serif";y=166;
    }
    async function finish() {
      signal.throwIfAborted();
      const blob=await new Promise<Blob|null>(resolve=>sheet.toBlob(resolve,"image/png"));
      if (!blob) throw Error("댓글 목록을 만들 수 없습니다.");
      const image=await pdf.embedPng(await blob.arrayBuffer());
      await image.embed();
      pdf.addPage([595,842]).drawImage(image,{x:0,y:0,width:595,height:842});
    }
    const segmenter=new Intl.Segmenter("ko",{granularity:"grapheme"});
    async function line(s:string,color:string) {
      if (y>1590) {await finish();begin();}
      ctx!.fillStyle=color;ctx!.fillText(s,84,y,1020);y+=38;
    }
    async function paragraph(value:string,color:string) {
      for (const part of value.split("\n")) {
        let buf="";
        for (const {segment} of segmenter.segment(part)) {
          if (buf&&ctx!.measureText(buf+segment).width>1020) {await line(buf,color);buf="";}
          buf+=segment;
        }
        await line(buf,color);
      }
    }
    begin();
    for (const c of items) {
      signal.throwIfAborted();
      await paragraph("#"+c.id+"  "+(c.author||"작성자 미상")+"  "+c.date,"#183668");
      await paragraph(c.location+(c.parent?" · #"+c.parent+" 답글":""),"#52647a");
      await paragraph(c.message,"#111827");
      y+=30;
    }
    await finish();
  }
  signal.throwIfAborted();
}
