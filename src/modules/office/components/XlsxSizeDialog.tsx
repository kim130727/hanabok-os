import {useRef,useState} from "react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {useModalFocus} from "./useOfficeFocus";
import {columnName,lineBounds,parseSize,type DimensionChange} from "../adapters/office/xlsxDimensions.js";

export const sizeLabels={
  "xlsx.831":"행 숨기기 취소", "xlsx.832":"열 숨기기 취소",
  "xlsx.833":"행 높이", "xlsx.834":"열 너비",
  "xlsx.835":"마우스로 행 높이 조절", "xlsx.836":"마우스로 열 너비 조절",
  "xlsx.837":"표준 행 높이", "xlsx.838":"표준 열 너비",
  "xlsx.839":"마지막 행으로 이동", "xlsx.840":"마지막 열로 이동"
} as const;
export type SizeCommand=keyof typeof sizeLabels;
export type SizeDraft={
  api:XlsxAsyncEditorApi;version:string;name:string;command:SizeCommand;
  change:DimensionChange;
};

export function initialChange(command:SizeCommand,first:number,last:number):DimensionChange {
  const row=["xlsx.831","xlsx.833","xlsx.835","xlsx.837"].includes(command);
  const mode=command==="xlsx.831" || command==="xlsx.832"?"show":
    command==="xlsx.837" || command==="xlsx.838"?"standard":"size";
  const label=(i:number)=>row?String(i+1):columnName(i+1);
  const range=first===last?label(first):label(Math.min(first,last))+":"+label(Math.max(first,last));
  return {axis:row?"row":"column",mode,range,value:row?15:9};
}

const field="mt-1 block w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-blue-700";
export function XlsxSizeDialog({draft,saving,close,apply}:{
  draft:SizeDraft;saving:boolean;close:()=>void;apply:(change:DimensionChange)=>Promise<void>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  const {command,change}=draft;
  const {mode,axis}=change;
  const row=axis==="row",standard=mode==="standard",show=mode==="show";
  const [range,setRange]=useState(change.range);
  const [amount,setAmount]=useState(String(change.value));
  const [error,setError]=useState("");
  const [busy,setBusy]=useState(false);
  let invalid="",target="시트 기본값";
  try {
    if (!standard) {
      const [a,b]=lineBounds(axis,range);
      if (row && b-a>=4096) throw Error("행은 한 번에 4,096개까지 변경할 수 있습니다.");
      target=(b-a+1).toLocaleString("ko-KR")+(row?"개 행":"개 열");
    }
    if (!show) parseSize(axis,Number(amount));
  } catch (err) {invalid=(err as Error).message;}
  async function submit() {
    if (busy || saving || invalid) return;
    setBusy(true);
    try {await apply({...change,range,value:Number(amount)});close();}
    catch(err) {setError(err instanceof Error?err.message:"시트 설정을 변경할 수 없습니다.");setBusy(false);}
  }
  return <dialog ref={ref} aria-label={sizeLabels[command]} onCancel={e=>{e.preventDefault();if(!busy)close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(408px,94vw)] max-h-[90vh] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form onSubmit={e=>{e.preventDefault();void submit();}} onChange={()=>setError("")}>
      <header className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-4">
        <h2 className="text-lg font-bold">{sizeLabels[command]}</h2>
        <span className="truncate rounded bg-emerald-50 px-2 py-1 text-xs font-semibold text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={busy} className="min-w-0 space-y-4 p-5 text-sm">
        {!standard && <label className="block">{row?"행 범위":"열 범위"}
          <input data-initial-focus={show?true:undefined} value={range} onChange={e=>setRange(e.target.value)}
            maxLength={20} className={field} placeholder={row?"2:5":"B:E"}/>
        </label>}
        {!show && <div><label className="block">{row?"높이 (pt)":"너비 (문자 단위)"}
          <input data-initial-focus type="number" step="0.01" min="1" max={row?409:255} className={field} value={amount}
            onChange={e=>setAmount(e.target.value)}/></label>
          <input type="range" min="1" max={row?409:255} step="0.01" value={Number(amount)||1} aria-label="크기 조절"
            className="mt-3 block w-full accent-blue-800" onChange={e=>setAmount(e.target.value)}/>
        </div>}
        <div className="rounded-lg bg-slate-50 p-3 text-xs leading-5" role="status">
          <strong className="block text-sm text-[#1b3c73]">{invalid?"입력 확인":target}</strong>
          {standard?"개별로 지정된 크기는 유지합니다.":show?"범위에서 숨긴 항목을 다시 표시합니다.":"범위 전체에 같은 크기를 적용합니다."}
          <p>적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다.</p>
        </div>
        {(invalid||error)&&<p role="alert" className="text-red-700">{invalid||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-5 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={busy} onClick={close}>취소</button>
        <button disabled={!!invalid||busy||saving} className="rounded-md bg-[#1b3c73] px-4 py-2 text-white disabled:opacity-40">적용</button>
      </footer>
    </form>
  </dialog>;
}
