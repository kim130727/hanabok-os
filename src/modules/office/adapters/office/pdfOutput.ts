export type PdfOptions = {
  title:string;
  author:string;
  subject:string;
  range:string;
  reverse:boolean;
  paper:"auto"|"A4"|"Letter";
  scale:number;
  perPage:1|2|4|6;
  quality:1|2;
};

export function outputOrder(range:string, total:number, reverse=false) {
  if(!Number.isSafeInteger(total) || total<1) throw new Error("출력할 슬라이드가 없습니다.");
  const items=new Set<number>();
  for(const token of (range.trim() || "1-"+total).split(",")){
    const parts=/^(\d+)(?:\s*-\s*(\d+))?$/.exec(token.trim());
    const first=Number(parts?.[1]), last=Number(parts?.[2]??first);
    if(!parts || first<1 || last<1 || first>total || last>total)
      throw new Error("슬라이드 범위를 확인하세요. 1~"+total+" 사이의 번호를 입력하세요.");
    for(let i=first;;i+=first<=last?1:-1){
      items.add(i-1);
      if(i===last) break;
    }
  }
  const ordered=[...items];
  return reverse?ordered.reverse():ordered;
}

// Read the OpenType OS/2 embedding flags for diagnostics. No font program is copied into the PDF.
export function embeddingPolicy(bytes:Uint8Array|null) {
  if(!bytes || bytes.length<12) return "확인 불가";
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  const count=view.getUint16(4);
  if(12+16*count>bytes.length) return "확인 불가";
  for(let i=0;i<count;i++){
    const pos=12+16*i;
    if(view.getUint32(pos)!==0x4f532f32) continue;
    const offset=view.getUint32(pos+8),length=view.getUint32(pos+12);
    if(length<10 || offset+length>bytes.length || offset<12+16*count) break;
    const flags=view.getUint16(offset+8);
    if(flags&2) return "임베딩 제한";
    if(flags&0x200) return "비트맵만 허용";
    const mode=flags&4?"미리보기·인쇄":flags&8?"편집 가능":"설치 가능";
    return mode+(flags&0x100?" · 부분 포함 금지":"");
  }
  return "확인 불가";
}

export function placement(options:PdfOptions,w:number,h:number,index:number) {
  const {scale,paper,perPage:n}=options;
  if(!Number.isFinite(scale) || scale<10 || scale>100) throw new Error("배율은 10~100%로 입력하세요.");
  if(!Number.isFinite(w+h) || w<=0 || h<=0) throw new Error("슬라이드 크기가 올바르지 않습니다.");
  const native=paper==="auto" && n===1;
  const [short,long]=paper==="Letter"?[612,792]:[595.28,841.89];
  const wide=n===4 || (n===1 && w>h);
  const [pageW,pageH]=native?[w,h]:wide?[long,short]:[short,long];
  const cols=n>=4?2:1, rows=n/cols;
  const margin=n===1?0:n===2?36:n===4?32:28;
  const gap=n===2?24:n===4?20:14;
  const slotW=(pageW-margin*2-(cols-1)*gap)/cols, slotH=(pageH-margin*2-(rows-1)*gap)/rows;
  const factor=Math.min(slotW/w,slotH/h)*scale/100;
  const width=w*factor,height=h*factor;
  const col=index%cols,row=Math.floor((index%n)/cols);
  return {pageW,pageH,box:{width,height,x:margin+col*(slotW+gap)+(slotW-width)/2,
    y:pageH-margin-row*(slotH+gap)-(slotH+height)/2}};
}

export async function buildSlidePdf(options:PdfOptions, source:{
  count:number;width:number;height:number;
  render:(index:number,quality:1|2)=>Promise<Uint8Array>;
},signal:AbortSignal,progress:(done:number,total:number)=>void){
  const order=outputOrder(options.range,source.count,options.reverse);
  const {pageW,pageH}=placement(options,source.width,source.height,0);
  signal.throwIfAborted();
  const {PDFDocument}=await import("pdf-lib");
  const pdf=await PDFDocument.create();
  pdf.setTitle(options.title.trim());
  pdf.setSubject(options.subject.trim());
  pdf.setAuthor(options.author.trim());
  pdf.setCreator("하나복오피스");
  progress(0,order.length);
  let page;
  for(const [i,index] of order.entries()){
    await new Promise(resolve=>setTimeout(resolve,0));
    signal.throwIfAborted();
    const png=await source.render(index,options.quality);
    signal.throwIfAborted();
    const image=await pdf.embedPng(png);
    await image.embed();
    if(!page || i%options.perPage===0) page=pdf.addPage([pageW,pageH]);
    page.drawImage(image,placement(options,source.width,source.height,i).box);
    progress(i+1,order.length);
  }
  signal.throwIfAborted();
  const bytes=await pdf.save();
  signal.throwIfAborted();
  const pages=Math.ceil(order.length/options.perPage);
  const check=await PDFDocument.load(bytes,{updateMetadata:false});
  if(check.getPageCount()!==pages || check.getPages().some(p=>
    Math.abs(p.getWidth()-pageW)>0.01 || Math.abs(p.getHeight()-pageH)>0.01))
    throw new Error("PDF 페이지 검증에 실패했습니다.");
  signal.throwIfAborted();
  return {bytes,order,pages};
}
