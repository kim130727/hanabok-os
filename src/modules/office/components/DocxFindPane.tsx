import {boundaries} from "../adapters/office/docxComments";
import {useMemo,useRef,useState,type KeyboardEvent} from "react";
import {ChevronDown,ChevronUp,Search,X} from "lucide-react";
import {useModalFocus} from "./useOfficeFocus";
import {changes,formats,initial,search,type Query,type Format,type Range} from "../adapters/office/docxFind";
import type {FindSource} from "../adapters/office/docxFindXml";

const input="block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2.5 py-2 text-sm";
const btn="rounded-md border border-slate-300 bg-white px-2.5 py-2 hover:bg-slate-50 disabled:opacity-50";
const note="text-xs leading-5 text-slate-600";
const visible=(s:string)=>s.replaceAll("\t","→").replaceAll("\n","¶");

export function DocxFindPane({source,close,save}:{
  source:FindSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const {rows,count}=source;
  const [q,setQuery]=useState<Query>({...initial,range:source.range});
  const [replacement,setReplacement]=useState("");
  const [index,setIndex]=useState(0);
  const [error,fail]=useState("");
  const result=useMemo(()=>{
    try {return {hits:search(rows,q),message:""};}
    catch (e) {return {hits:[],message:(e as Error).message};}
  },[rows,q]);
  const {hits,message}=result;
  const hit=hits[index],row=hit&&rows[hit.at];
  const text=row?row.value+"\n":"";
  const {edits,invalid}=useMemo(()=>{
    try {return {edits:changes(rows,hits,replacement),invalid:""};}
    catch (e) {return {edits:[],invalid:(e as Error).message};}
  },[rows,hits,replacement]);
  const current=!!hit&&edits.includes(hit);
  const selected=q.range&&rows[q.range.at];
  function update(patch:Partial<Query>) {
    setQuery({...q,...patch});setIndex(0);fail("");
  }
  function move(direction:number) {
    if (hits.length) setIndex(i=>(i+hits.length+direction)%hits.length);
  }
  function submit(only?:number) {
    try {save(source.replace(q,replacement,only));}
    catch (e) {fail((e as Error).message);}
  }
  function check(key:"exact"|"whole"|"wild"|"header"|"note",id:number,label:string) {
    return <label className="flex items-center gap-1.5">
      <input type="checkbox" checked={q[key]} data-command={"docx."+id}
        disabled={!!q.range&&(key==="header"||key==="note")} onChange={e=>update({[key]:e.target.checked})}/>{label}
    </label>;
  }
  function select(range:Range) {update({range,header:false,note:false});}
  function selectText(target:HTMLTextAreaElement) {
    const {selectionStart:start,selectionEnd:end}=target;
    if (q.range&&start<end&&(start!==q.range.start||end!==q.range.end))
      select({at:q.range.at,start,end});
  }
  // Read-only text areas may swallow cursor keys inside the editor. Keep the
  // anchor fixed while extending in either direction, including across emoji.
  function extend(e:KeyboardEvent<HTMLTextAreaElement>) {
    if (!e.shiftKey||e.ctrlKey||e.metaKey||e.altKey||!["ArrowLeft","ArrowRight"].includes(e.key)) return;
    e.preventDefault();
    const target=e.currentTarget;
    const {selectionStart:start,selectionEnd:end,selectionDirection:direction}=target;
    const anchor=direction==="backward"?end:start,focus=direction==="backward"?start:end;
    const points=boundaries(target.value);
    const next=e.key==="ArrowRight"?points.find(p=>p>focus):points.reverse().find(p=>p<focus);
    if (next===undefined) return;
    target.setSelectionRange(Math.min(next,anchor),Math.max(next,anchor),next<anchor?"backward":"forward");
    selectText(target);
  }
  return <dialog ref={dialog} aria-label="상세 찾기 및 바꾸기" onCancel={e=>{e.preventDefault();close();}}
    onKeyDown={e=>e.stopPropagation()} className="my-0 mr-0 ml-auto h-[100dvh] max-h-[100dvh] w-[28rem] max-w-full bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex h-full flex-col">
      <header className="flex items-center gap-2 border-b border-slate-200 p-4 text-blue-950">
        <Search size={19}/><h2 className="flex-1 text-base font-semibold">상세 찾기 및 바꾸기</h2>
        <button aria-label="닫기" onClick={close}><X size={18}/></button>
      </header>
      <section className="min-h-0 flex-1 space-y-4 overflow-y-auto p-4">
        <div className="space-y-2">
          <label className="font-semibold" htmlFor="hb-find-term">찾을 내용</label>
          <input id="hb-find-term" data-initial-focus className={input} placeholder="검색어 입력" maxLength={160}
            value={q.term} onChange={e=>update({term:e.target.value})}
            onKeyDown={e=>{if (e.key==="Enter"&&!e.nativeEvent.isComposing) {e.preventDefault();move(e.shiftKey?-1:1);}}}/>
          <div className="flex flex-wrap gap-2 text-xs">
            <button className={btn} data-command="docx.684" disabled={q.term.length>158} onClick={()=>update({term:q.term+"^p"})}>문단 기호 ^p</button>
            <button className={btn} data-command="docx.685" disabled={q.term.length>158} onClick={()=>update({term:q.term+"^t"})}>탭 ^t</button>
          </div>
          <div className="flex flex-wrap gap-x-4 gap-y-2 pt-1">
            {check("exact",681,"대소문자 구분")}{check("whole",682,"단어 전체")}{check("wild",683,"와일드카드")}
          </div>
          {q.wild&&<p className={note}>? 한 글자 · * 여러 글자 또는 빈 문자열 · 탭과 문단 기호는 직접 지정하세요.</p>}
          <label className="flex items-center gap-3"><span className="shrink-0">직접 서식</span>
            <select className={input} data-command="docx.686" aria-label="직접 서식" value={q.format}
              onChange={e=>update({format:e.target.value as Format})}>
              {Object.entries(formats).map(([id,label])=><option key={id} value={id}>{label}</option>)}
            </select>
          </label>
        </div>
        <fieldset className="space-y-2 rounded-lg border border-slate-200 p-3">
          <legend className="px-1 font-semibold">검색 범위</legend>
          <div className="flex flex-wrap gap-x-4 gap-y-2">
            <label className="flex items-center gap-1.5">
              <input type="checkbox" data-command="docx.687" disabled={!count} checked={!!q.range}
                onChange={e=>e.target.checked?select(source.range??{at:0,start:0,end:rows[0].value.length}):update({range:undefined})}/>
              선택 영역만
            </label>
            {check("header",689,"머리글")}{check("note",690,"각주")}
          </div>
          {q.range&&selected&&<>
            <select className={input} aria-label="본문 문단" value={q.range.at} onChange={e=>{
              const at=Number(e.target.value);select({at,start:0,end:rows[at].value.length});
            }}>
              {rows.slice(0,count).map((r,i)=><option key={i} value={i}>{r.label} · {r.value.slice(0,28)}</option>)}
            </select>
            <p className={note}>아래에서 글자를 드래그해 범위를 좁힐 수 있습니다.</p>
            <textarea className={input} readOnly aria-label="선택할 본문" rows={2} value={selected.value}
              onKeyDown={extend} onKeyUp={e=>selectText(e.currentTarget)} onMouseUp={e=>selectText(e.currentTarget)}
              onSelect={e=>selectText(e.currentTarget)} onBlur={e=>selectText(e.currentTarget)}/>
            <p className="break-all text-xs text-blue-800">선택한 내용 · {visible(selected.value.slice(q.range.start,q.range.end))||"없음"}</p>
          </>}
          <p className={note}>일반 본문만 변경합니다. 머리글·각주·문단 기호는 검색 전용입니다.</p>
        </fieldset>
        <div className="space-y-2 rounded-lg bg-slate-50 p-3">
          <div className="flex items-center gap-1.5">
            <strong role="status" className="flex-1 text-blue-900">{hit?(index+1)+" / "+hits.length+"건 · "+row.label:q.term?"일치 항목 없음":"검색어를 입력하세요"}</strong>
            <button className={btn} disabled={hits.length<2} aria-label="이전 결과" onClick={()=>move(-1)}><ChevronUp size={16}/></button>
            <button className={btn} disabled={hits.length<2} aria-label="다음 결과" onClick={()=>move(1)}><ChevronDown size={16}/></button>
          </div>
          {hit&&<p className="whitespace-pre-wrap break-all leading-6">
            {visible(text.slice(Math.max(0,hit.start-40),hit.start))}
            <mark className="rounded bg-amber-200 px-0.5">{visible(text.slice(hit.start,hit.end))}</mark>
            {visible(text.slice(hit.end,hit.end+40))}
          </p>}
        </div>
        <label className="block font-semibold">바꿀 내용
          <input className={input+" mt-1 font-normal"} maxLength={500} value={replacement} placeholder="비워 두면 일치한 본문 삭제"
            onChange={e=>{setReplacement(e.target.value);fail("");}}/>
        </label>
      </section>
      <footer className="space-y-2 border-t border-slate-200 p-4">
        {(message||invalid||error)&&<p role="alert" className="text-red-700">{message||invalid||error}</p>}
        <p data-command="docx.688" className="font-semibold">본문 {edits.length}건 {replacement?"변경":"삭제"} 예정 · 사본으로 저장</p>
        <div className="grid grid-cols-2 gap-2">
          <button className={btn} disabled={!current} onClick={()=>submit(index)}>현재 바꾸기</button>
          <button className="rounded-md bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
            disabled={!edits.length} onClick={()=>submit()}>모두 바꾸기</button>
        </div>
      </footer>
    </div>
  </dialog>;
}
