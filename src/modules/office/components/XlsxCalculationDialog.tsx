import {useLayoutEffect,useRef,useState} from "react";
import {Calculator} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {policyError,type CalculationProgress,type CalculationPolicy,type CalculationRequest} from "../adapters/office/xlsxCalculation.js";
import {useModalFocus} from "./useOfficeFocus";

export type CalculationDraft={api:XlsxAsyncEditorApi;version:string;name:string;policy:CalculationPolicy};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
export function XlsxCalculationDialog({draft,saving,close,apply}:{
  draft:CalculationDraft;saving:boolean;close:()=>void;apply:(request:CalculationRequest,signal:AbortSignal,progress:(update:CalculationProgress)=>void)=>Promise<void>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  const [scope,setScope]=useState<CalculationRequest["scope"]>("all");
  const [mode,setMode]=useState(draft.policy.mode);
  const [iterate,setIterate]=useState(draft.policy.iterate);
  const [count,setCount]=useState(String(draft.policy.count));
  const [delta,setDelta]=useState(String(draft.policy.delta));
  const [error,setError]=useState("");
  const job=useRef<AbortController|null>(null);
  const stop=useRef<HTMLButtonElement>(null);
  const [progress,setProgress]=useState<CalculationProgress|null>(null);
  const busy=!!progress;
  useLayoutEffect(()=>()=>job.current?.abort(),[]);
  useLayoutEffect(()=>{if (busy) stop.current?.focus();},[busy]);
  function cancel() {
    if (job.current) job.current.abort();
    else close();
  }
  const one=scope==="sheet";
  const policy=one?draft.policy:{mode,iterate,count:Number(count),delta:Number(delta)};
  const invalid=policyError(policy);
  async function submit() {
    if (job.current || saving || invalid) return;
    const controller=new AbortController();
    job.current=controller;
    setError("");
    setProgress({label:"편집본 준비"});
    try {
      await apply({...policy,scope},controller.signal,setProgress);
      close();
    } catch (err) {
      if (!controller.signal.aborted) setError(err instanceof Error?err.message:"계산할 수 없습니다.");
    } finally {
      job.current=null;
      setProgress(null);
    }
  }
  return <dialog ref={ref} aria-label="계산 옵션" className="m-auto w-[min(440px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40"
    onCancel={e=>{e.preventDefault();cancel();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}>
    <form className="flex max-h-[90vh] flex-col" onChange={()=>setError("")} onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 font-bold">
        <Calculator size={18} className="text-emerald-700"/>계산 옵션
      </header>
      <div className="min-h-0 space-y-4 overflow-auto px-5 py-4 text-sm">
        <label className="block font-semibold">계산 범위
          <select data-initial-focus className={field} disabled={busy} value={scope}
            onChange={e=>setScope(e.target.value as CalculationRequest["scope"])}>
            <option value="all" data-commands="xlsx.905 xlsx.906 xlsx.907 xlsx.908 xlsx.909">통합 문서 전체</option>
            <option value="sheet" data-command="xlsx.903">현재 시트만 · {draft.name}</option>
            <option value="rebuild" data-command="xlsx.904">캐시 비우고 전체 계산</option>
          </select>
        </label>
        <p className="text-xs leading-5 text-slate-600">{one?
          "다른 시트의 저장값을 사용합니다. 통합 문서의 계산 설정은 바뀌지 않습니다.":
          (scope==="rebuild"?"이전 계산값을 지우고 ":"")+"변경·삭제된 이름과 시트 간 참조를 따라 종속 수식을 다시 계산합니다."}</p>
        {!one&&<fieldset className="space-y-3 border-t border-slate-200 pt-3" disabled={busy}>
          <label className="block font-semibold">계산 방식
            <select className={field} value={mode} onChange={e=>setMode(e.target.value as CalculationPolicy["mode"])}>
              <option value="auto" data-command="xlsx.901">자동</option>
              <option value="autoNoTable" data-command="xlsx.902">데이터 표 제외 자동</option>
              {draft.policy.mode==="manual"&&<option value="manual">수동 설정 유지</option>}
            </select>
          </label>
          <p className="text-xs leading-5 text-slate-600">일반 수식은 편집할 때 갱신합니다. 가상 분석 데이터 표는 저장값을 유지하고 자동 모드에서는 Excel에서 다시 계산합니다.</p>
          <label className="flex items-center gap-2 font-semibold">
            <input type="checkbox" data-command="xlsx.910" checked={iterate} onChange={e=>setIterate(e.target.checked)} className="accent-emerald-700"/>반복 계산 사용
          </label>
          {iterate&&<>
            <div className="grid grid-cols-2 gap-3">
              <label className="min-w-0 text-xs font-semibold">최대 반복 횟수
                <input type="number" step="any" className={field} value={count} onChange={e=>setCount(e.target.value)}/>
              </label>
              <label className="min-w-0 text-xs font-semibold">변화 한도
                <input type="number" step="any" className={field} value={delta} onChange={e=>setDelta(e.target.value)}/>
              </label>
            </div>
            <p className="text-xs leading-5 text-slate-600">같은 시트에서 자기 셀을 직접 참조하는 산술식만 지원합니다. 계산을 적용하거나 편집본을 저장할 때 반복합니다.</p>
          </>}
        </fieldset>}
        <p className="rounded-md bg-slate-50 p-3 text-xs leading-5 text-slate-600">적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다.</p>
        {(error||invalid)&&<p role="alert" className="text-sm text-red-700">{error||invalid}</p>}
      </div>
      {progress&&<div role="status" className="border-t border-slate-200 bg-slate-50 px-5 py-3 text-sm">
        <div className="flex justify-between gap-2">
          <span>{progress.label} 중…</span>
          {progress.total!=null&&<span>{progress.done} / {progress.total}</span>}
        </div>
        <progress aria-label="재계산 진행" className="mt-2 block h-2 w-full accent-emerald-700"
          value={progress.done} max={progress.total}/>
      </div>}
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-5 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" ref={stop} onClick={cancel}>{busy?"계산 중지":"취소"}</button>
        <button disabled={!!invalid||busy||saving} className="rounded-md bg-[#1b3c73] px-4 py-2 text-white disabled:opacity-40">{busy?"계산 중…":"계산 적용"}</button>
      </footer>
    </form>
  </dialog>;
}
