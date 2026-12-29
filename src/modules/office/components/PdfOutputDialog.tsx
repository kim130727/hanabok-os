import {useEffect,useRef,useState} from "react";
import {downloadName} from "../adapters/office/inputSafety.js";
import {buildSlidePdf,type PdfOptions} from "../adapters/office/pdfOutput";
import {useModalFocus} from "./useOfficeFocus";

type Source=Parameters<typeof buildSlidePdf>[1] & {dispose:()=>void;fonts:Set<string>};
type Props={
  initial:PdfOptions;
  prepare:(signal:AbortSignal)=>Promise<Source>;
  close:()=>void;
};
const field="block mt-1 w-full min-w-0 rounded border border-slate-300 p-2 text-sm";
const button="rounded border px-3 py-2 text-xs font-semibold";
export function PdfOutputDialog({initial,prepare,close}:Props){
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [options,setOptions]=useState(initial);
  const job=useRef<AbortController|null>(null);
  const url=useRef("");
  const [progress,setProgress]=useState<{done:number;total:number}|null>(null);
  const [message,setMessage]=useState("");
  const [error,setError]=useState("");
  const [fonts,setFonts]=useState<string[]>([]);
  const [ready,setReady]=useState(false);
  function clearUrl(){
    if(url.current) URL.revokeObjectURL(url.current);
    url.current="";
  }
  useEffect(()=>()=>{job.current?.abort();job.current=null;clearUrl();},[]);
  function edit(change:Partial<PdfOptions>){
    setOptions(prev=>({...prev,...change}));
    clearUrl();
    setReady(false);setError("");setMessage("");setFonts([]);
  }
  function cancel(){
    if(job.current){job.current.abort();setMessage("출력 취소 중…");}
    else close();
  }
  async function generate(){
    if(job.current) return;
    const controller=new AbortController();
    job.current=controller;
    const {signal}=controller;
    clearUrl();setError("");setReady(false);setFonts([]);
    setProgress({done:0,total:0});setMessage("슬라이드와 글꼴 확인 중…");
    let source:Source|undefined;
    try{
      source=await prepare(signal);
      const result=await buildSlidePdf(options,source,signal,(done,total)=>{
        if(signal.aborted) return;
        setProgress({done,total});
        setMessage(done===total?"PDF 검증 중…":"슬라이드 변환 중 · "+done+" / "+total);
      });
      signal.throwIfAborted();
      url.current=URL.createObjectURL(new Blob([new Uint8Array(result.bytes)],{type:"application/pdf"}));
      setFonts([...source.fonts]);
      setMessage("출력 준비 완료 · "+result.order.length+"장 · "+result.pages+"쪽");
      setReady(true);
    } catch(e){
      clearUrl();
      if(job.current===controller){
        setMessage(signal.aborted?"출력을 취소했습니다.":"");
        if(!signal.aborted) setError(e instanceof Error?e.message:"PDF 생성 실패");
      }
    } finally {
      source?.dispose();
      if(job.current===controller){job.current=null;setProgress(null);}
    }
  }
  const name=downloadName(options.title.replace(/\.pptx$/i,"")+(options.perPage===1?"":"_유인물"+options.perPage+"장"),"pdf");
  return <dialog ref={dialog} aria-label="PDF 출력" onCancel={e=>{e.preventDefault();cancel();}}
    className="m-auto p-5 w-[min(540px,94vw)] max-h-[90dvh] overflow-auto rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="space-y-4 text-xs" onSubmit={e=>{e.preventDefault();void generate();}}>
      <h2 className="font-bold text-lg text-blue-950">PDF 출력</h2>
      <fieldset disabled={!!progress} className="grid grid-cols-2 gap-3 min-w-0">
        <label className="col-span-2" data-command-id="core.251">PDF 제목
          <input className={field} required value={options.title} onChange={e=>edit({title:e.target.value})}/></label>
        <label>작성자<input className={field} value={options.author} onChange={e=>edit({author:e.target.value})}/></label>
        <label>주제<input className={field} value={options.subject} onChange={e=>edit({subject:e.target.value})}/></label>
        <label>슬라이드 범위<input className={field} placeholder="전체 또는 3, 1-2" value={options.range} onChange={e=>edit({range:e.target.value})}/></label>
        <label>출력 순서<select className={field} data-command-id="core.255" value={options.reverse?"reverse":"input"}
          onChange={e=>edit({reverse:e.target.value==="reverse"})}><option value="input">입력 순서</option><option value="reverse">역순</option></select></label>
        <label>용지 크기<select className={field} data-command-id="core.254" value={options.paper} onChange={e=>edit({paper:e.target.value as PdfOptions["paper"]})}>
          <option value="auto">자동</option><option>A4</option><option>Letter</option></select></label>
        <label>쪽당 슬라이드<select className={field} value={options.perPage} onChange={e=>edit({perPage:Number(e.target.value) as PdfOptions["perPage"]})}>
          {[1,2,4,6].map(n=><option key={n} value={n}>{n}장</option>)}</select></label>
        <label>배율 (%)<input className={field} data-command-id="core.256" type="number" min="10" max="100" required value={options.scale||""}
          onChange={e=>edit({scale:Number(e.target.value)})}/></label>
        <label>이미지 품질<select className={field} value={options.quality} onChange={e=>edit({quality:Number(e.target.value) as 1|2})}>
          <option value="1">표준 (1×)</option><option value="2">높음 (2×)</option></select></label>
      </fieldset>
      <p data-command-id="core.252" className="text-slate-600">자동 용지는 한 장일 때 원본 크기, 유인물은 A4입니다. 이미지로 출력하므로 글꼴 파일과 검색 가능한 텍스트는 포함되지 않습니다.</p>
      {fonts.length>0 && <details data-command-id="core.253"><summary className="cursor-pointer font-semibold">글꼴 확인 및 대체 기록</summary>
        {fonts.map(line=><p key={line} className="mt-1 break-all">{line}</p>)}</details>}
      <div role="status" aria-atomic="true">{message}</div>
      {progress && <progress data-command-id="core.260" className="w-full" aria-label="PDF 출력 진행" max={progress.total||1} value={progress.total?progress.done:undefined}/>}
      {error && <p role="alert" className="text-rose-700">{error}</p>}
      {ready && <div className="space-y-2" data-command-id="core.259">
        <div className="flex flex-wrap gap-3 text-blue-800 underline">
          <a href={url.current} download={name}>PDF 다운로드</a>
          <a href={url.current} target="_blank" rel="noopener noreferrer">인쇄 미리보기</a>
        </div>
        <p data-command-id="core.257">인쇄 창이 열리지 않으면 팝업 설정을 확인하거나 PDF를 내려받아 인쇄하세요. 출력이 멈추면 프린터 연결과 대기열을 확인하세요.</p>
      </div>}
      <footer className="flex justify-end gap-2">
        <button className={button} type="button" data-command-id="core.258" onClick={cancel}>{progress?"출력 취소":"닫기"}</button>
        {!progress && <button className={button+" bg-blue-900 text-white"} type="submit">PDF 생성</button>}
      </footer>
    </form>
  </dialog>;
}
