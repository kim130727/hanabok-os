import {useRef,useState} from "react";
import {ArrowRight,ClipboardPaste} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {pasteModes,pastePlan,type PasteRequest,type PasteMode} from "../adapters/office/xlsxPasteSpecial.js";
import {useModalFocus} from "./useOfficeFocus";

export type PasteDraft={api:XlsxAsyncEditorApi;version:string;name:string;source:string;destination:string};
const help:Record<PasteMode,string>={
  add:"대상에 원본을 더합니다.",
  subtract:"대상에서 원본을 뺍니다.",
  multiply:"대상에 원본을 곱합니다.",
  divide:"대상을 원본으로 나눕니다. 0으로 나누면 #DIV/0! 오류가 표시됩니다.",
  values:"수식은 계산된 값으로 바꾸고 원본의 숫자 형식을 함께 붙입니다.",
  formulas:"수식의 상대 참조를 새 위치로 옮깁니다. 고정 참조는 유지합니다.",
  widths:"대상 열의 너비만 바꿉니다. 셀 내용과 숨김 상태는 유지합니다.",
  noBorders:"대상 테두리를 유지하고 원본의 내용과 셀 서식을 붙입니다.",
  notes:"원본에 있는 메모만 복사합니다. 대상의 값과 수식은 유지합니다.",
  validation:"원본의 유효성 검사만 복사하고 규칙의 상대 참조를 옮깁니다."
};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const option="inline-flex flex-1 items-center justify-center gap-1 rounded-md border border-slate-300 px-2 py-2 text-xs font-semibold hover:bg-slate-50 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900";
export function XlsxPasteSpecialDialog({draft,apply,close,busy}:{
  draft:PasteDraft;apply:(request:PasteRequest)=>Promise<void>;close:()=>void;busy:boolean;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [source,setSource]=useState(draft.source);
  const [destination,setDestination]=useState(draft.destination);
  const [mode,choose]=useState<PasteMode>("values");
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const request={source,destination,mode};
  let plan:ReturnType<typeof pastePlan>|undefined,issue="";
  if (source && destination) {
    try {plan=pastePlan(request);}
    catch(e) {issue=e instanceof Error?e.message:"범위를 확인하세요.";}
  }
  async function submit() {
    if (!plan || busy || working) return;
    setWorking(true);
    try {await apply(request);close();}
    catch(e) {fail(e instanceof Error?e.message:"붙여넣기에 실패했습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="선택 붙여넣기" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <ClipboardPaste size={18} className="text-emerald-700"/>선택 붙여넣기
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={working} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <div className="grid grid-cols-[1fr_auto_1fr] items-end gap-2 text-xs font-semibold">
          <label className="min-w-0">원본 범위
            <input className={field} value={source} required placeholder="A1:A3" spellCheck={false}
              onChange={e=>{setSource(e.target.value);fail("");}}/>
          </label>
          <ArrowRight size={16} className="mb-3 text-slate-500"/>
          <label className="min-w-0">붙여넣을 위치
            <input className={field} value={destination} required placeholder="D1" spellCheck={false}
              onChange={e=>{setDestination(e.target.value);fail("");}}/>
          </label>
        </div>
        <p className="text-xs leading-5 text-slate-600">현재 시트에서 원본과 대상의 시작 셀을 지정하세요. 원본 크기의 배수로 대상을 지정하면 반복해서 붙입니다.</p>
        <div className="grid grid-cols-2 gap-1.5" role="group" aria-label="붙여넣을 항목">
          {pasteModes.map(([id,label],i)=><button key={id} type="button" className={option}
            data-command={"xlsx."+(991+i)} aria-pressed={mode===id} onClick={()=>{choose(id);fail("");}}>{label}</button>)}
        </div>
        <section className="space-y-1 rounded-lg bg-emerald-50 p-3 text-xs leading-5 text-emerald-950" aria-live="polite">
          {plan&&<p className="break-all font-semibold">{plan.source.a1} → {plan.target.a1} · {plan.target.count}셀</p>}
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
