import type {Line,NumberedLine} from "./docxLineNumbers";
import type {LineSource} from "./docxLinesXml";

type Frame={width:number;height:number;canvas:HTMLCanvasElement;overlay:HTMLCanvasElement|null};
const mismatch="편집기에서 모든 쪽의 본문 줄을 확인할 수 없습니다. DOCX 사본으로 저장하세요.";

// Only body paragraphs are indexed in document.xml. Cell and note paragraphs
// have separate IDs, so do not number their runs as part of the main story.
export function lineFrames(source:LineSource,root:HTMLElement,total:number) {
  const frames:Frame[]=[],lines:Line[]=[];
  const seen=new Map<number,number>();
  const tables=new Set<string>();
  const texts=new Map<number,string>();
  let problem="";
  const pages=Array.from(root.querySelectorAll<HTMLElement>(".canvas-page .layout-page-mirror"))
    .sort((a,b)=>Number(a.dataset.pageIndex)-Number(b.dataset.pageIndex));
  for (const mirror of pages) {
    const page=Number(mirror.dataset.pageIndex);
    const paper=mirror.closest(".canvas-page");
    const canvas=paper?.querySelector<HTMLCanvasElement>("canvas[data-page-index]");
    const width=parseFloat(mirror.style.width)*0.75,height=parseFloat(mirror.style.height)*0.75;
    const rect=mirror.getBoundingClientRect();
    if (!canvas || !width || !height || !rect.width || !rect.height || page!==frames.length ||
        Number(canvas.dataset.pageIndex)!==page) {problem=mismatch;break;}
    frames.push({width,height,canvas,overlay:paper?.querySelector<HTMLCanvasElement>("canvas[data-hb-oblique]")??null});
    const sx=width/rect.width,sy=height/rect.height;
    for (const block of mirror.querySelectorAll<HTMLElement>(".layout-page-content > [data-block-id]")) {
      const id=block.dataset.blockId!;
      if (id.startsWith("body:table:")) {
        if (!tables.has(id)) {
          tables.add(id);
          lines.push({page,paragraph:-1,section:Number(mirror.dataset.sectionIndex||0),text:"",x:0,y:0,rtl:false});
        }
        continue;
      }
      const match=/^body:p(\d+)$/.exec(id);
      if (!match) { if (id.startsWith("body:")) problem=mismatch;continue; }
      const paragraph=Number(match[1]);
      const row=source.paragraphs[paragraph];
      if (!row) {problem=mismatch;continue;}
      const start=Number(block.dataset.fromLine),end=Number(block.dataset.toLine);
      if ((seen.get(paragraph)??0)!==start) problem=mismatch;
      seen.set(paragraph,end);
      const groups:{x:number;end:number;y:number;text:string;size:number}[]=[];
      for (const run of block.querySelectorAll<HTMLElement>(".layout-run-text")) {
        const box=run.getBoundingClientRect();
        if (!box.height) continue;
        const y=(box.top+box.height/2-rect.top)*sy;
        const size=box.height*sy;
        const x=(box.left-rect.left)*sx,right=(box.right-rect.left)*sx;
        const last=groups.at(-1);
        if (last && Math.abs(y-last.y)<Math.min(size,last.size)*0.6) {
          last.x=Math.min(x,last.x);
          last.end=Math.max(last.end,right);
          last.text+=run.textContent??"";
        } else groups.push({x,end:right,y,text:run.textContent??"",size});
      }
      if (!groups.length && !row.text.trim()) continue;
      texts.set(paragraph,(texts.get(paragraph)??"")+groups.map(g=>g.text).join(""));
      if (groups.length!==end-start) problem=mismatch;
      for (const g of groups) {
        const rtl=block.dir==="rtl";
        lines.push({page,section:row.section,paragraph,text:g.text,x:rtl?g.end:g.x,y:g.y,rtl});
      }
    }
  }
  // Reject mismatched paragraph indices or incomplete mirrors instead of
  // printing the right numbers next to unrelated text.
  const normalized=(s:string)=>s.replace(/\s/g,"").normalize("NFC");
  if (frames.length!==total || !total || source.paragraphs.some((p,i)=>
      p.text.trim() && (!seen.has(i) || !normalized(texts.get(i)??"").includes(normalized(p.text)))) ||
      source.tables!==tables.size) problem=mismatch;
  return {frames,lines,problem};
}

export type Frames=ReturnType<typeof lineFrames>;

export async function pagePng({canvas,overlay}:Frame) {
  if (!canvas.isConnected || !canvas.width || !canvas.height) throw Error(mismatch);
  const copy=document.createElement("canvas");
  copy.width=canvas.width;
  copy.height=canvas.height;
  const context=copy.getContext("2d");
  if (!context) throw Error("인쇄용 페이지를 만들 수 없습니다.");
  context.fillStyle="white";
  context.fillRect(0,0,copy.width,copy.height);
  context.drawImage(canvas,0,0);
  if (overlay) context.drawImage(overlay,0,0,copy.width,copy.height);
  const blob=await new Promise<Blob|null>(resolve=>copy.toBlob(resolve,"image/png"));
  copy.width=copy.height=0;
  if (!blob) throw Error("인쇄용 페이지를 만들 수 없습니다.");
  return blob.arrayBuffer();
}

export async function linePdf(layout:Frames,rows:NumberedLine[],signal:AbortSignal) {
  if (layout.problem) throw Error(layout.problem);
  const {PDFDocument,StandardFonts}=await import("pdf-lib");
  const doc=await PDFDocument.create();
  const font=await doc.embedFont(StandardFonts.Helvetica);
  const labels=new Map<number,NumberedLine[]>();
  for (const row of rows) if (row.label) {
    const list=labels.get(row.page)??[];
    list.push(row);
    labels.set(row.page,list);
  }
  for (const [i,frame] of layout.frames.entries()) {
    signal.throwIfAborted();
    const {width,height}=frame;
    const image=await doc.embedPng(await pagePng(frame));
    await image.embed();
    const page=doc.addPage([width,height]);
    page.drawImage(image,{x:0,y:0,width,height});
    for (const row of labels.get(i)??[]) {
      const size=9;
      const w=font.widthOfTextAtSize(row.label,size);
      const x=row.rtl?row.x+row.gap:row.x-row.gap-w;
      if (x<0 || x+w>width || row.y<5 || row.y>height-5)
        throw Error("줄 번호가 용지를 벗어납니다. 본문과의 거리를 줄이세요.");
      page.drawText(row.label,{x,y:height-row.y-3,size,font});
    }
  }
  signal.throwIfAborted();
  return doc.save();
}
