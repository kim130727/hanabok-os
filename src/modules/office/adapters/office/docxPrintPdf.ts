import type {DocxEditorRef} from "@betteroffice/docx-react";
import {appendComments} from "./docxCommentPrint";
import {pagePng} from "./docxLinePrint";
import {printBox,printOrder,type PrintOptions} from "./docxPrint";
import type {PrintSource} from "./docxPrintXml";
import {updateDocxItalicPreview} from "../../components/docxItalicPreview";

const delay=(ms:number)=>new Promise<void>(resolve=>setTimeout(resolve,ms));
type Prepared=ReturnType<PrintSource["prepare"]>;
type Viewer=Pick<DocxEditorRef,"whenLayoutComplete"|"scrollToPage">;

async function frame(root:HTMLElement,viewer:Viewer,page:number,signal:AbortSignal) {
  viewer.scrollToPage(page);
  const index=page-1;
  for (let i=0;i<80;i++) {
    signal.throwIfAborted();
    await delay(i?75:150);
    signal.throwIfAborted();
    const mirror=root.querySelector<HTMLElement>('.layout-page-mirror[data-page-index="'+index+'"]');
    const paper=mirror?.closest(".canvas-page");
    const canvas=paper?.querySelector<HTMLCanvasElement>('canvas[data-page-index="'+index+'"]');
    if (!mirror||!canvas?.width||!canvas.height) continue;
    const width=parseFloat(mirror.style.width)*0.75,height=parseFloat(mirror.style.height)*0.75;
    if (!width||!height) continue;
    // The worker commits its painted canvas after mounting the layout mirror.
    await delay(120);
    signal.throwIfAborted();
    if (!canvas.isConnected||Number(canvas.dataset.pageIndex)!==index) continue;
    updateDocxItalicPreview(root);
    const overlay=paper?.querySelector<HTMLCanvasElement>("canvas[data-hb-oblique]")??null;
    const png=await pagePng({canvas,overlay,width,height});
    return {mirror,width,height,png};
  }
  throw Error(page+"쪽의 인쇄 영역을 확인할 수 없습니다.");
}

export async function printPdf(root:HTMLElement,viewer:Viewer,data:Prepared,o:PrintOptions,
  current:number,signal:AbortSignal,progress:(message:string)=>void) {
  const {PDFDocument}=await import("pdf-lib");
  await document.fonts.ready;
  const total=await viewer.whenLayoutComplete({timeoutMs:30000});
  signal.throwIfAborted();
  const order=printOrder(o,total,current);
  const pdf=await PDFDocument.create();
  const ids=new Set<string>();
  let sheet;
  for (const [index,page] of order.entries()) {
    signal.throwIfAborted();
    progress(page+"쪽 변환 중 · "+(index+1)+" / "+order.length);
    const {mirror,width,height,png}=await frame(root,viewer,page,signal);
    signal.throwIfAborted();
    if (o.comments) {
      for (const block of mirror.querySelectorAll<HTMLElement>(".layout-page-content > [data-block-id]")) {
        const match=/^body:p(\d+)$/.exec(block.dataset.blockId??"");
        if (match) for (const id of data.anchors.get(Number(match[1]))??[]) ids.add(id);
      }
    }
    const {paper,box}=printBox(width,height,index,o.twoUp);
    if (!sheet||!o.twoUp||index%2===0) sheet=pdf.addPage(paper);
    const image=await pdf.embedPng(png);
    await image.embed();
    sheet.drawImage(image,box);
  }
  const bodyCount=pdf.getPageCount();
  const parents=new Map(data.comments.map(c=>[c.id,c.parent]));
  const comments=data.comments.filter(c=>{
    let id=c.id;
    const seen=new Set<string>();
    while (id&&!seen.has(id)) {
      if (ids.has(id)) return true;
      seen.add(id);
      id=parents.get(id)??"";
    }
    return false;
  });
  await appendComments(pdf,comments,signal);
  const bytes=await pdf.save();
  signal.throwIfAborted();
  const check=await PDFDocument.load(bytes,{updateMetadata:false});
  if (bodyCount!==Math.ceil(order.length/(o.twoUp?2:1))||check.getPageCount()!==pdf.getPageCount())
    throw Error("PDF 쪽 수를 확인할 수 없습니다.");
  return {bytes,order,bodyCount,comments:comments.length,pages:check.getPageCount()};
}
