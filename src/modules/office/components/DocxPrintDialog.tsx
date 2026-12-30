import {useEffect,useRef,useState,type ReactNode} from "react";
import {Printer,X} from "lucide-react";
import type {DocxEditorRef} from "@betteroffice/docx-react";
import {downloadName} from "../adapters/office/inputSafety.js";
import {printDefaults,printOrder,paragraphRange,type PrintOptions} from "../adapters/office/docxPrint";
import type {PrintSource} from "../adapters/office/docxPrintXml";
import {printPdf} from "../adapters/office/docxPrintPdf";
import {useModalFocus} from "./useOfficeFocus";

type Render=(bytes:Uint8Array,ready:(api:DocxEditorRef)=>void,fail:()=>void)=>ReactNode;
type Job={controller:AbortController;data:ReturnType<PrintSource["prepare"]>;started:boolean};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";
const button="rounded-md border border-slate-300 px-3 py-2 font-semibold disabled:opacity-50";
export function DocxPrintDialog({source,title,close,render}:{
  source:PrintSource;title:string;close:()=>void;render:Render;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const surface=useRef<HTMLDivElement>(null);
  const active=useRef<Job|null>(null);
  const link=useRef("");
  const [job,setJob]=useState<Job|null>(null);
  const [o,set]=useState(()=>printDefaults(source.initial));
  const [status,report]=useState("");
  const [error,fail]=useState("");
  function clear() {
    if (link.current) URL.revokeObjectURL(link.current);
    link.current="";
  }
  useEffect(()=>()=>{active.current?.controller.abort();active.current=null;clear();},[]);
  useEffect(()=>{
    if (!job) return;
    surface.current?.setAttribute("inert","");
    const timer=window.setTimeout(()=>{
      if (active.current===job&&!job.started) stop("인쇄 문서가 준비되지 않았습니다. 다시 시도하세요.");
    },45000);
    return ()=>window.clearTimeout(timer);
  },[job]);
  function change(patch:Partial<PrintOptions>) {
    clear();fail("");report("");set(prev=>({...prev,...patch}));
  }
  function stop(message="") {
    active.current?.controller.abort();
    active.current=null;setJob(null);
    fail(message);report(message?"":"출력을 취소했습니다.");
  }
  function cancel() {
    if (active.current) stop();
    else close();
  }
  let issue="",summary="";
  try {
    if (o.scope==="selection") {
      const [first,last]=paragraphRange(o,source.labels.length);
      summary=(last-first+1)+"개 문단을 별도로 조판합니다.";
    } else {
      const order=printOrder(o,source.total,source.current);
      summary=order.slice(0,10).join(", ")+(order.length>10?" …":"")+"쪽 · 본문 "+Math.ceil(order.length/(o.twoUp?2:1))+"장 예상";
    }
  } catch(e) {issue=(e as Error).message;}
  function start() {
    if (active.current||issue) return;
    clear();fail("");report("인쇄용 문서 준비 중…");
    try {
      const task={data:source.prepare(o),controller:new AbortController(),started:false};
      active.current=task;setJob(task);
    } catch(e) {report("");fail((e as Error).message);}
  }
  async function generate(task:Job,api:DocxEditorRef) {
    if (active.current!==task||task.started||!surface.current) return;
    task.started=true;
    try {
      const result=await printPdf(surface.current,api,task.data,o,source.current,task.controller.signal,report);
      if (active.current!==task) return;
      link.current=URL.createObjectURL(new Blob([new Uint8Array(result.bytes)],{type:"application/pdf"}));
      report("PDF "+result.pages+"장 · 본문 "+result.order.length+"쪽"+(o.comments?" · 주석 "+result.comments+"개":""));
      active.current=null;setJob(null);
    } catch(e) {
      if (active.current===task) stop((e as Error).message);
    }
  }
  const scopes=[["all","전체",null],["current","현재 쪽","docx.652"],["range","쪽 범위","docx.653"],["selection","선택 문단","docx.651"]] as const;
  return <dialog ref={dialog} aria-label="인쇄 상세" onCancel={e=>{e.preventDefault();cancel();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==="p") e.preventDefault();}}
    className="m-auto w-[32rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/15">
    <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
      <Printer size={18}/><h2 className="flex-1 text-base font-semibold">인쇄 상세</h2>
      <span className="text-xs">현재 {source.current} / {source.total}쪽</span>
      <button aria-label="인쇄 상세 닫기" onClick={()=>{stop();close();}}><X size={18}/></button>
    </header>
    <form className="space-y-4 p-4" onSubmit={e=>{e.preventDefault();start();}}>
      <fieldset disabled={!!job} className="min-w-0 space-y-4">
        <div role="radiogroup" aria-label="인쇄 범위" className="grid grid-cols-2 gap-2">
          {scopes.map(([scope,label,id])=><label key={scope} className={"flex items-center gap-2 rounded-md border px-3 py-2 "+
            (o.scope===scope?"border-blue-600 bg-blue-50 font-semibold text-blue-800":"border-slate-200")}>
            <input type="radio" name="scope" data-command={id} checked={o.scope===scope} data-initial-focus={scope==="all"?true:undefined}
              onChange={()=>change({scope})}/>{label}
          </label>)}
        </div>
        {o.scope==="range"&&<label className="block">출력할 쪽
          <input className={field} maxLength={512} placeholder="예) 1, 3-5" value={o.range} onChange={e=>change({range:e.target.value})}/>
        </label>}
        {o.scope==="selection"&&<div className="space-y-2">
          {(["first","last"] as const).map(key=>{
            const label=key==="first"?"시작 문단":"끝 문단";
            return <label className="block" key={key}>{label}
              <select className={field} aria-label={label} value={o[key]} onChange={e=>{
                const index=Number(e.target.value);
                change(key==="first"?{first:index,last:Math.max(o.last,index)}:{last:index});
              }}>
                <option value="-1">문단 선택</option>
                {source.labels.map((item,i)=><option key={i} value={i}>{item}</option>)}
              </select>
            </label>;
          })}
          <p className="text-xs text-slate-600">일반 본문 문단만 새로 조판합니다. 표와 머리글·바닥글은 제외됩니다.</p>
        </div>}
        <div className="flex flex-wrap items-center gap-4">
          <label className="min-w-0 flex-1">홀짝 선택
            <select className={field} aria-label="홀짝 선택" value={o.parity} onChange={e=>change({parity:e.target.value as PrintOptions["parity"]})}>
              <option value="all">모든 쪽</option><option value="odd" data-command="docx.654">홀수 쪽</option>
              <option value="even" data-command="docx.655">짝수 쪽</option>
            </select>
          </label>
          <label className="flex items-center gap-2"><input data-command="docx.656" type="checkbox" checked={o.reverse} onChange={e=>change({reverse:e.target.checked})}/>역순 출력</label>
        </div>
        <div className="grid grid-cols-2 gap-3 border-t border-slate-200 pt-3">
          {([["twoUp","한 장에 두 쪽","docx.657"],["comments","주석 포함","docx.658"],
             ["hidden","숨김 텍스트 출력","docx.659"],["background","배경 그림 출력","docx.660"]] as const)
            .map(([key,label,id])=><label key={key} className="flex items-center gap-2">
              <input type="checkbox" data-command={id} checked={o[key]} onChange={e=>change({[key]:e.target.checked})}/>{label}
            </label>)}
        </div>
      </fieldset>
      <div className="space-y-1 rounded-lg bg-slate-50 p-3 text-xs text-slate-600">
        {summary&&<p className="font-semibold text-blue-950">{summary}</p>}
        <p className="break-keep">{o.twoUp?"가로 A4에 왼쪽부터 배치합니다. ":""}이미지 PDF로 출력합니다. 조판에 따라 쪽 수가 달라질 수 있습니다.</p>
        {o.comments&&<p>출력한 본문 문단의 주석과 작성자를 별도 부록에 넣습니다.</p>}
        {o.hidden&&<p className="text-amber-900">숨겨 둔 내용이 PDF에 표시됩니다.</p>}
      </div>
      {(error||issue)&&<p role="alert" className="text-red-700">{error||issue}</p>}
      <p role="status" aria-live="polite">{status}</p>
      {link.current&&<div className="flex flex-wrap gap-4 font-semibold text-blue-800 underline">
        <a href={link.current} download={downloadName(title.replace(/\.docx$/i,""),"pdf")}>PDF 다운로드</a>
        <a href={link.current} target="_blank" rel="noopener noreferrer">인쇄 미리보기</a>
      </div>}
      <footer className="flex justify-end gap-2">
        <button className={button} type="button" onClick={cancel}>{job?"출력 취소":"닫기"}</button>
        <button className={button+" bg-blue-700 text-white"} disabled={!!job||!!issue}>PDF 생성</button>
      </footer>
    </form>
    {job&&<div aria-hidden="true" ref={surface} style={{position:"fixed",top:0,left:0,width:1100,height:1400,opacity:0,pointerEvents:"none"}}>
      {render(job.data.buffer,api=>void generate(job,api),()=>{if(active.current===job) stop("인쇄 사본을 열 수 없습니다.");})}
    </div>}
  </dialog>;
}
