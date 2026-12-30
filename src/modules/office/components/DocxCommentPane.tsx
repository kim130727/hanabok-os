import {useEffect,useRef,useState} from "react";
import {MessageSquare,Printer,X} from "lucide-react";
import {downloadName} from "../adapters/office/inputSafety.js";
import {boundaries,modes,overlaps,selectedComments,type CommentItem,type Draft,type Mode} from "../adapters/office/docxComments";
import type {CommentSource} from "../adapters/office/docxCommentsXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm";
const btn="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm disabled:opacity-50";
const primary="rounded-md bg-blue-700 px-3 py-2 text-sm text-white disabled:opacity-50";
const title=(c:CommentItem)=>"#"+c.id+" · "+(c.author||"작성자 미상")+" · "+c.message.slice(0,38);

export function DocxCommentPane({source,close,save,reveal,print,file}:{
  source:CommentSource;close:()=>void;save:(bytes:Uint8Array)=>void;file:string;
  reveal:(id:number)=>Promise<boolean>;print:(items:CommentItem[],signal:AbortSignal)=>Promise<Uint8Array>;
}) {
  const ref=useRef<HTMLDialogElement>(null),job=useRef<AbortController|null>(null);
  const {draft,list,labels,editable}=source;
  const [mode,view]=useState<"new"|"list"|"print">(list.length||!editable?"list":"new");
  const [d,update]=useState(draft);
  const [at,select]=useState(0);
  const [error,fail]=useState("");
  const [confirm,ask]=useState(false);
  const [busy,wait]=useState(false);
  const [scope,setScope]=useState<"selected"|"all"|"none">("none");
  const [ids,pick]=useState(new Set<string>());
  useEffect(()=>{
    const el=ref.current!;
    el.showModal();
    el.querySelector("select")?.focus();
    return ()=>{job.current?.abort();el.close();};
  },[]);
  function change(patch:Partial<Draft>) {fail("");update({...d,...patch});}
  function jump(i:number) {
    select(i);ask(false);fail("");
    const id=list[i]?.id;
    if (id&&/^\d+$/.test(id)) void reveal(Number(id)).catch(()=>false);
  }
  const item=list[at];
  const nearby=list.flatMap((c,i)=>i!==at&&item?.anchor&&c.anchor&&overlaps(c.anchor,item.anchor)?[i]:[]);
  const printable=selectedComments(list,scope,ids);
  const multi=d.mode==="multi",cell=d.mode==="cell",point=d.mode==="point";
  const options=labels.map((v,i)=><option key={i} value={i}>{i+1}. {v.slice(0,38)||"빈 문단"}</option>);
  const length=(i:number)=>boundaries(labels[i]??"").length-1;
  let quote="",problem="";
  if (mode==="new") try {quote=source.preview(d);} catch(err) {problem=(err as Error).message;}
  async function pdf() {
    const controller=new AbortController();
    job.current=controller;wait(true);fail("");
    try {
      const data=await print(printable,controller.signal);
      if (controller.signal.aborted) return;
      const url=URL.createObjectURL(new Blob([new Uint8Array(data)],{type:"application/pdf"}));
      const link=document.createElement("a");
      link.href=url;link.download=downloadName(file.replace(/\.docx$/i,"")+"-검토","pdf");link.click();
      setTimeout(()=>URL.revokeObjectURL(url),15000);
    } catch(err) {if (!controller.signal.aborted) fail((err as Error).message);}
    finally {if (!controller.signal.aborted) wait(false);}
  }
  function write() {
    try {save(source.save(mode==="new"?d:item.id));} catch(err) {fail((err as Error).message);}
  }
  return <dialog ref={ref} aria-label="댓글 관리" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="my-auto ml-auto mr-2 w-[28rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex max-h-[94dvh] flex-col text-sm text-slate-800">
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <MessageSquare size={18}/><h2 className="flex-1 text-base font-semibold">댓글 관리</h2>
        <button aria-label="댓글 관리 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="flex gap-1 px-4 pt-3">
        {(["list","new","print"] as const).map(k=>k==="new"&&!editable?null:
          <button key={k} className={mode===k?primary:btn} aria-pressed={mode===k} disabled={busy}
            onClick={()=>{view(k);ask(false);fail("");}}>{k==="list"?"목록":k==="new"?"새 댓글":"인쇄"}</button>)}
      </div>
      <section className="min-h-0 space-y-3 overflow-y-auto p-4">
        {mode==="new"?<>
          <label className="block">댓글 위치
            <select className={field} aria-label="댓글 위치" value={d.mode}
              onChange={e=>change({mode:e.target.value as Mode,start:0,end:0,last:d.first+1})}>
              {(Object.keys(modes) as Mode[]).map((k,i)=><option key={k} value={k} data-command={"docx."+(591+i)}>{modes[k]}</option>)}
            </select>
          </label>
          {cell?<label className="block">대상 셀
            <select className={field} aria-label="대상 셀" value={d.cell} onChange={e=>change({cell:Number(e.target.value)})}>
              {source.cells.map((v,i)=><option key={i} value={i}>{v}</option>)}
            </select>
          </label>:<>
            <label className="block">시작 문단
              <select className={field} aria-label="시작 문단" value={d.first}
                onChange={e=>{const first=Number(e.target.value);change({first,last:first+1,start:0,end:0});}}>{options}</select>
            </label>
            {multi&&<label className="block">끝 문단
              <select className={field} aria-label="끝 문단" value={d.last} onChange={e=>change({last:Number(e.target.value),end:0})}>
                <option value={labels.length}>끝 문단 선택</option>{options}
              </select>
            </label>}
            <div className="flex gap-3">
              <label className="min-w-0 flex-1">시작 (0~{length(d.first)})
                <input className={field} type="number" aria-label="시작 위치" min="0" value={d.start} onChange={e=>change({start:Number(e.target.value)})}/>
              </label>
              {!point&&<label className="min-w-0 flex-1">끝 (0~{length(multi?d.last:d.first)})
                <input className={field} type="number" aria-label="끝 위치" min="0" value={d.end} onChange={e=>change({end:Number(e.target.value)})}/>
              </label>}
            </div>
            <p className="text-xs text-slate-600">0은 문단 맨 앞이며 숫자는 앞에서부터 센 글자 수입니다.</p>
          </>}
          {!problem&&<p aria-label="댓글 대상" className="max-h-24 overflow-auto whitespace-pre-wrap break-words rounded-md bg-amber-50 p-3">
            {quote||(point?d.start+"자 뒤에 삽입":"빈 셀")}
          </p>}
          <label className="block">작성자
            <input className={field} data-command="docx.597" maxLength={80} value={d.author} onChange={e=>change({author:e.target.value})}/>
          </label>
          <label className="block">댓글 내용
            <textarea className={field} rows={3} maxLength={4000} value={d.message} onChange={e=>change({message:e.target.value})}/>
          </label>
          <p className="text-xs text-slate-600">새 댓글에만 작성자를 지정합니다. 기존 작성자와 작성 시각은 유지됩니다.</p>
        </>:mode==="print"?<>
          <label className="block">인쇄할 댓글
            <select className={field} aria-label="인쇄할 댓글" data-command="docx.599" value={scope} disabled={busy}
              onChange={e=>setScope(e.target.value as typeof scope)}>
              <option value="none">본문만</option><option value="selected">선택한 댓글 포함</option><option value="all">전체 댓글 포함</option>
            </select>
          </label>
          {scope==="selected"&&list.map(c=><label key={c.id} className="flex items-start gap-2 break-words">
            <input type="checkbox" checked={ids.has(c.id)} disabled={busy} onChange={e=>{
              const next=new Set(ids);if (e.target.checked) next.add(c.id);else next.delete(c.id);pick(next);
            }}/>{title(c)}
          </label>)}
          <p className="text-xs text-slate-600">화면에 표시된 본문 뒤에 댓글 {printable.length}건을 별도 목록으로 붙입니다. 답글은 각각 선택하세요.</p>
        </>:item?<>
          <label className="block">댓글 목록 ({list.length}건)
            <select aria-label="댓글 목록" className={field} size={4} value={at} onChange={e=>jump(Number(e.target.value))}>
              {list.map((c,i)=><option key={i} value={i}>{title(c)}</option>)}
            </select>
          </label>
          <div className="space-y-2 break-words">
            <h3 className="font-semibold text-blue-950">{item.author||"작성자 미상"}{item.parent&&" · #"+item.parent+" 답글"}</h3>
            <p data-command="docx.598" className="text-xs text-slate-600">{item.date||"작성 시각 없음"}</p>
            <p className="max-h-32 overflow-auto whitespace-pre-wrap">{item.message}</p>
            <p className="font-medium">{item.location}</p>
            {item.quote&&<p className="max-h-24 overflow-auto whitespace-pre-wrap rounded-md bg-amber-50 p-3">{item.quote}</p>}
          </div>
          {!!nearby.length&&<label className="block">같은 위치에 겹친 댓글
            <select aria-label="겹친 댓글" data-command="docx.595" className={field} value="" onChange={e=>jump(Number(e.target.value))}>
              <option value="" disabled>댓글 {nearby.length}건 중 선택</option>
              {nearby.map(i=><option key={i} value={i}>{title(list[i])}</option>)}
            </select>
          </label>}
          {editable&&item.deletable&&<label className="flex items-start gap-2">
            <input type="checkbox" data-command="docx.596" checked={confirm} onChange={e=>ask(e.target.checked)}/>
            사본에서 대상 글자만 삭제하고 댓글 유지
          </label>}
        </>:<p>표시할 댓글이 없습니다.</p>}
        {!editable&&<p className="text-xs text-slate-600">읽기 전용으로 검토하고 있습니다.</p>}
      </section>
      {(error||problem)&&<p role="alert" className="px-4 py-2 text-red-700">{error||problem}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        <button className={btn} onClick={close}>닫기</button>
        {mode==="print"?<button className={primary+" flex items-center gap-2"} disabled={busy||scope==="selected"&&!printable.length}
          onClick={()=>void pdf()}><Printer size={16}/>{busy?"생성 중":"인쇄용 PDF"}</button>:
          mode==="new"?<button className={primary} disabled={!!problem||!d.author.trim()||!d.message.trim()} onClick={write}>댓글 사본 저장</button>:
          confirm&&<button className={primary} onClick={write}>글자를 삭제한 사본 저장</button>}
      </footer>
    </div>
  </dialog>;
}
