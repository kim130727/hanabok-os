import {useRef,useState} from "react";
import {ArrowRight,ArrowDownToLine} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {fillModes,fillPlan,type FillRequest,type FillMode} from "../adapters/office/xlsxAutoFill.js";
import {useModalFocus} from "./useOfficeFocus";

export type AutoFillTools={modes:typeof fillModes;open:(mode:FillMode)=>void};
export type FillDraft={api:XlsxAsyncEditorApi;version:string;name:string;source:string;mode:FillMode};
const help:Record<FillMode,string>={
  values:"계산된 값만 반복하고 대상의 서식은 유지합니다.",
  formats:"원본의 셀 서식만 반복합니다. 기존 값과 수식은 유지합니다.",
  extend:"대상의 서식을 유지합니다. 등차수열은 간격을 이어 가고 수식은 상대 참조를 옮깁니다.",
  custom:"시작 셀에 있는 항목부터 목록 순서대로 반복합니다.",
  days:"월, 월요일, Mon, Monday와 같은 요일 이름을 순서대로 채웁니다.",
  months:"1월, Jan, January와 같은 월 이름을 순서대로 채웁니다.",
  quarters:"1~4, 1분기~4분기 또는 Q1~Q4를 반복합니다.",
  growth:"이전 값에 증가율을 반복 적용합니다. 100에서 10%씩 증가하면 110, 121이 됩니다.",
  workdays:"토요일과 일요일을 건너뛰고 시각을 유지합니다. 공휴일은 포함합니다.",
  interpolate:"두 끝값은 유지하고 그 사이만 일정한 간격의 숫자로 채웁니다."
};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
export function XlsxAutoFillDialog({draft,apply,close,busy}:{
  draft:FillDraft;apply:(request:FillRequest)=>Promise<void>;close:()=>void;busy:boolean;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [source,setSource]=useState(draft.source);
  const [end,setEnd]=useState("");
  const [mode,choose]=useState(draft.mode);
  const [rate,setRate]=useState("10");
  const [list,setList]=useState("");
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const request={source,end,mode,list,rate:rate.trim()?Number(rate):undefined};
  let plan:ReturnType<typeof fillPlan>|undefined,issue="";
  if (source && end) {
    try {plan=fillPlan(request);}
    catch(e) {issue=e instanceof Error?e.message:"범위를 확인하세요.";}
  }
  async function submit() {
    if (!plan || busy || working) return;
    setWorking(true);
    try {await apply(request);close();}
    catch(e) {fail(e instanceof Error?e.message:"자동 채우기에 실패했습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="자동 채우기" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <ArrowDownToLine size={18} className="text-emerald-700"/>자동 채우기
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={working} onChange={()=>fail("")} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <label className="block text-xs font-semibold">채우기 방식
          <select className={field} value={mode} onChange={e=>choose(e.target.value as FillMode)}>
            {fillModes.map(([id,label])=><option key={id} value={id}>{label}</option>)}
          </select>
        </label>
        <div className="grid grid-cols-[1fr_auto_1fr] items-end gap-2 text-xs font-semibold">
          <label className="min-w-0">원본 범위
            <input className={field} value={source} required placeholder="A1" spellCheck={false}
              onChange={e=>setSource(e.target.value)}/>
          </label>
          <ArrowRight size={16} className="mb-3 text-slate-500"/>
          <label className="min-w-0">끝 셀
            <input className={field} value={end} required placeholder="A10" spellCheck={false}
              onChange={e=>setEnd(e.target.value)}/>
          </label>
        </div>
        <p className="text-xs leading-5 text-slate-600">같은 행이나 열에서 채울 방향의 끝 셀을 입력하세요. 원본을 포함해 최대 4,096셀까지 가능합니다.</p>
        {mode==="growth"&&<label className="block text-xs font-semibold">증가율 (%)
          <input type="number" step="any" className={field} value={rate} required onChange={e=>setRate(e.target.value)}/>
        </label>}
        {mode==="custom"&&<label className="block text-xs font-semibold">목록 항목 (쉼표 또는 줄바꿈으로 구분)
          <textarea rows={3} className={field} value={list} required placeholder="준비, 검토, 완료" onChange={e=>setList(e.target.value)}/>
        </label>}
        <section className="space-y-1 rounded-lg bg-emerald-50 p-3 text-xs leading-5 text-emerald-950" aria-live="polite">
          {plan&&<p className="break-all font-semibold">채울 범위 {plan.target.a1} · {plan.target.count}셀</p>}
          <p>{help[mode]}</p>
        </section>
        <p className="text-xs leading-5 text-slate-600">적용하면 대상에 덮어쓰고 편집기를 다시 엽니다. 실행 취소 기록이 초기화됩니다.</p>
        {(issue||error)&&<p role="alert" className="text-sm text-red-700">{issue||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!plan||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
