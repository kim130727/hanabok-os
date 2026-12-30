import {useEffect,useRef,useState} from "react";
import {FlipHorizontal2,FlipVertical2,PanelRight,RotateCcw,X} from "lucide-react";
import {cropUnits,differs,edges,identify,reset,type Format} from "../adapters/office/docxPictureFormat";
import {fileBytes,prepare,type Asset} from "../adapters/office/docxPictureMedia";
import type {PictureSource} from "../adapters/office/docxPictureWrapXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const labels={l:"왼쪽",r:"오른쪽",t:"위쪽",b:"아래쪽"};
const formats=["PNG","JPEG","GIF","SVG","EMF"];

function Preview({blob,d,ratio}:{blob?:Blob;d:Format;ratio:number}) {
  const [url,setUrl]=useState("");
  useEffect(()=>{
    const next=blob?URL.createObjectURL(blob):"";
    setUrl(next);
    return ()=>{if (next) URL.revokeObjectURL(next);};
  },[blob]);
  const {l,r,t,b}=cropUnits(d.crop);
  const w=100000-l-r,h=100000-t-b;
  return <div className="flex h-44 items-center justify-center rounded-lg bg-slate-100 p-3">
    {url?<div className="relative overflow-hidden shadow-sm" style={{width:Math.min(300,150*ratio),
      maxWidth:"100%",aspectRatio:String(ratio),transform:"scale("+(d.flipH?-1:1)+","+(d.flipV?-1:1)+")"}}>
      <img src={url} alt="그림 서식 미리보기" className="absolute max-w-none" style={{width:10000000/w+"%",
        height:10000000/h+"%",left:-l*100/w+"%",top:-t*100/h+"%"}}/>
    </div>:<p className="text-xs text-slate-600">표시할 미리보기가 없습니다.</p>}
  </div>;
}

export function DocxPictureFormatPane({source,panel,save,close}:{
  source:PictureSource;panel:string;save:(bytes:Uint8Array)=>void;close:()=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [insert,setInsert]=useState(panel==="insert");
  const [index,setIndex]=useState(source.selected);
  const picture=source.pictures[index];
  const [paragraph,setParagraph]=useState(source.currentParagraph<0?source.paragraphs.length:source.currentParagraph);
  const [asset,setAsset]=useState<Asset>();
  const [emf,setEmf]=useState<Uint8Array>();
  const [pending,setPending]=useState(false);
  const [error,setError]=useState("");
  const initial=insert?reset:picture?.format??reset;
  const [d,setDraft]=useState<Format>(initial);
  const [existing,setExisting]=useState<Blob>();
  useEffect(()=>{setExisting(insert?undefined:source.preview(index));},[source,insert,index]);
  const problem=insert?"":picture?.problem||picture?.issue;
  let invalid="",enabled=false;
  try {
    cropUnits(d.crop);
    enabled=!pending&&!problem&&(insert?!!asset:!!picture&&differs(initial,d));
  } catch (err) {invalid=(err as Error).message;}
  function update(next:Format) {setDraft(next);setError("");}
  async function choose(file:File,preview=false) {
    setPending(true);
    setAsset(undefined);
    update(reset);
    if (!preview) setEmf(undefined);
    try {
      const bytes=await fileBytes(file);
      if (preview&&emf) setAsset(await prepare(emf,bytes));
      else if (identify(bytes)==="emf") setEmf(bytes);
      else setAsset(await prepare(bytes));
    } catch (err) {setError((err as Error).message);}
    finally {setPending(false);}
  }
  const blob=insert?asset?.display:existing;
  const ratio=insert&&asset?asset.width/asset.height:picture?picture.cx/picture.cy:1;
  const tag=insert?asset?.kind.toUpperCase()??(emf?"EMF":""):picture?.source||picture?.href?.split(".").pop()?.toUpperCase();
  return <dialog ref={dialog} aria-label="그림 서식" onKeyDown={e=>e.stopPropagation()} onCancel={close}
    className="my-auto ml-auto mr-0 h-dvh max-h-dvh w-[25rem] max-w-full bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/20">
    <form className="flex h-full flex-col text-sm" onSubmit={async e=>{
      e.preventDefault();
      if (!enabled) return;
      setPending(true);
      try {
        const bytes=insert?await source.insertCopy(paragraph,asset!,d):source.formatCopy(index,d);
        if (dialog.current?.open) save(bytes);
      } catch(err) {setError((err as Error).message);setPending(false);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <PanelRight size={18}/><h2 className="flex-1 text-base font-semibold">그림 서식</h2>
        <button type="button" aria-label="서식 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 flex-1 space-y-4 overflow-y-auto px-5 py-4">
        {source.pictures.length>0&&<div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-1">
          {["본문 그림 편집","새 그림 삽입"].map((label,i)=><button type="button" key={label}
            aria-pressed={insert===!!i} disabled={pending||insert===!!i} onClick={()=>{
              setInsert(!!i);setAsset(undefined);setEmf(undefined);update(i?reset:picture?.format??reset);
            }} className={"rounded-md py-2 "+(insert===!!i?"bg-white font-semibold text-blue-800 shadow-sm":"text-slate-600")}>{label}</button>)}
        </div>}
        {insert?<div className="space-y-3">
          <label className="block">삽입 위치
            <select className={field} aria-label="삽입 위치" value={paragraph} onChange={e=>setParagraph(Number(e.target.value))}>
              {source.paragraphs.map((name,i)=><option key={i} value={i}>{name} 끝</option>)}
              <option value={source.paragraphs.length}>문서 끝에 새 문단</option>
            </select>
          </label>
          <label className="block">그림 파일 · 최대 8MB
            <input type="file" aria-label="그림 파일" className={field} accept=".png,.jpg,.jpeg,.gif,.svg,.emf" disabled={pending}
              onChange={e=>{const file=e.target.files?.[0];if (file) void choose(file);}}/>
          </label>
          <div className="flex flex-wrap gap-2 text-xs text-slate-500">
            {formats.map((f,i)=><span key={f} data-command={"docx."+(481+i)}
              className={tag===f?"font-semibold text-blue-800":""}>{f}</span>)}
          </div>
          {emf&&<label className="block">EMF 대신 표시할 PNG
            <input type="file" aria-label="표시용 PNG" className={field} disabled={pending} accept=".png"
              onChange={e=>{const file=e.target.files?.[0];if (file) void choose(file,true);}}/>
          </label>}
          <p className="text-xs leading-relaxed text-slate-600">원본을 보존합니다. GIF는 첫 화면, SVG는 기본 도형과 글자, EMF는 함께 선택한 PNG로 표시합니다.</p>
        </div>:<label className="block">본문 그림
          <select aria-label="본문 그림" className={field} value={index} onChange={e=>{
            const i=Number(e.target.value);setIndex(i);update(source.pictures[i].format);
          }}>
            <option value={-1} disabled>그림 선택</option>
            {source.pictures.map((p,i)=><option key={i} value={i}>{i+1}. {p.label}</option>)}
          </select>
        </label>}
        {!problem&&(insert?asset:picture)&&<>
          <div className="space-y-2">
            <div className="flex justify-between text-xs text-slate-600"><span>자르기와 반전 미리보기</span><span>{tag}</span></div>
            <Preview blob={blob} d={invalid?initial:d} ratio={ratio}/>
          </div>
          <div className="grid grid-cols-2 gap-2">
            {(["flipH","flipV"] as const).map((key,i)=><button type="button" key={key} data-command={"docx."+(486+i)}
              aria-pressed={d[key]} onClick={()=>update({...d,[key]:!d[key]})}
              className={"flex items-center justify-center gap-2 rounded border py-2 "+(d[key]?
                "border-blue-700 bg-blue-700 text-white":"border-slate-300")}>
              {i?<FlipVertical2 size={16}/>:<FlipHorizontal2 size={16}/>}{i?"세로 반전":"가로 반전"}</button>)}
          </div>
          <fieldset>
            <legend className="mb-2 font-semibold">원본에서 자르기 (%)</legend>
            <div className="grid grid-cols-2 gap-3">
              {edges.map((key,i)=><label className="min-w-0 text-xs" key={key}>{labels[key]}
                <input type="number" min="0" max="100" step="0.001" className={field} aria-label={labels[key]+" 자르기"}
                  data-command={i<2?"docx.488":"docx.489"} value={d.crop[key]}
                  onChange={e=>update({...d,crop:{...d.crop,[key]:e.target.value}})}/>
              </label>)}
            </div>
          </fieldset>
          <button type="button" data-command="docx.490" className="flex items-center gap-2 text-blue-800" onClick={()=>update(reset)}>
            <RotateCcw size={15}/>그림 재설정</button>
          <p className="text-xs text-slate-600">재설정하면 자르기와 반전만 해제합니다.</p>
        </>}
      </div>
      {(problem||invalid||error)&&<p role="alert" className="px-5 py-2 text-red-700">{problem||invalid||error}</p>}
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!enabled} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">서식 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
