import {useRef,useState,type PointerEvent} from "react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {useModalFocus} from "./useOfficeFocus";
import {columnName} from "../adapters/office/xlsxDimensions.js";
import {shiftLabels,shiftKind,shiftPlan,type ShiftRequest} from "../adapters/office/xlsxShiftPlan.js";

export type ShiftDraft={api:XlsxAsyncEditorApi;version:string;name:string;request:ShiftRequest};

function header(node:Element|null) {
  const cell=node?.closest<HTMLElement>("[data-row],[data-col]");
  const group=cell?.parentElement?.dataset.testid;
  const row=group==="xlsx-row-headers";
  if (!cell || (!row && group!=="xlsx-column-headers")) return;
  const index=Number(row?cell.dataset.row:cell.dataset.col);
  if (Number.isInteger(index)) return {row,label:row?String(index+1):columnName(index+1)};
}

export function useLineDrag(enabled:boolean,open:(request:ShiftRequest)=>void) {
  const drag=useRef<{row:boolean;label:string;pointer:number}|null>(null);
  const [hint,setHint]=useState("");
  function target(e:PointerEvent<HTMLDivElement>) {
    const element=document.elementFromPoint(e.clientX,e.clientY);
    if (e.currentTarget.contains(element)) return header(element);
  }
  function finish(e:PointerEvent<HTMLDivElement>,apply:boolean) {
    const from=drag.current;
    if (!from || e.pointerId!==from.pointer) return;
    drag.current=null;
    setHint("");
    const to=target(e);
    if (enabled && apply && to && to.row===from.row && to.label!==from.label)
      open({command:from.row?"xlsx.847":"xlsx.848",range:from.label,destination:to.label});
  }
  return {hint,handlers:{
    onPointerDownCapture(e:PointerEvent<HTMLDivElement>) {
      if (!enabled || !e.shiftKey || !e.isPrimary || e.button!==0 || drag.current) return;
      const from=header(e.target instanceof Element?e.target:null);
      if (!from) return;
      e.preventDefault();
      e.stopPropagation();
      e.currentTarget.setPointerCapture(e.pointerId);
      drag.current={...from,pointer:e.pointerId};
    },
    onPointerMoveCapture(e:PointerEvent<HTMLDivElement>) {
      const from=drag.current;
      if (from?.pointer!==e.pointerId) return;
      const to=target(e);
      setHint(to && to.row===from.row?(from.row?"행":"열")+" 이동  "+from.label+" → "+to.label:"같은 머리글 위에 놓으세요.");
    },
    onPointerUpCapture:(e:PointerEvent<HTMLDivElement>)=>finish(e,true),
    onPointerCancelCapture:(e:PointerEvent<HTMLDivElement>)=>finish(e,false),
    onLostPointerCapture:(e:PointerEvent<HTMLDivElement>)=>finish(e,false)
  }};
}

const field="block mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-blue-700";
export function XlsxShiftDialog({draft,saving,close,apply}:{
  draft:ShiftDraft;saving:boolean;close:()=>void;apply:(request:ShiftRequest)=>Promise<void>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  const {command}=draft.request;
  const {row,line,remove,move,visible}=shiftKind(command);
  const [range,setRange]=useState(draft.request.range);
  const [destination,setDestination]=useState(draft.request.destination??"");
  const [error,setError]=useState("");
  const [busy,setBusy]=useState(false);
  const request={command,range,destination};
  const axis=row?"행":"열";
  let invalid="";
  try {shiftPlan(request);} catch (err) {invalid=(err as Error).message;}
  async function submit() {
    if (invalid || busy || saving) return;
    setBusy(true);
    try {await apply(request);close();}
    catch (err) {setError(err instanceof Error?err.message:"변경할 수 없습니다.");setBusy(false);}
  }
  return <dialog ref={ref} aria-label={shiftLabels[command]}
    onCancel={e=>{e.preventDefault();if(!busy)close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(408px,94vw)] max-h-[90vh] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form onSubmit={e=>{e.preventDefault();void submit();}} onChange={()=>setError("")}>
      <header className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-4">
        <h2 className="shrink-0 text-lg font-bold">{shiftLabels[command]}</h2>
        <span className="truncate rounded bg-emerald-50 px-2 py-1 text-xs font-semibold text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={busy} className="min-w-0 space-y-4 p-5 text-sm">
        <label className="block">{line?axis+" 범위":"셀 범위"}
          <input data-initial-focus value={range} onChange={e=>setRange(e.target.value)}
            maxLength={28} className={field} placeholder={!line?"A2:C3":row?"2:5":"B:E"}/>
        </label>
        {move && <label className="block">이동 후 첫 {axis}
          <input value={destination} className={field} onChange={e=>setDestination(e.target.value)} maxLength={8} placeholder={row?"5":"E"}/>
        </label>}
        <div role="status" className="space-y-2 rounded-lg bg-slate-50 p-3 text-xs leading-5">
          <strong className="block text-sm text-[#1b3c73]">
            {move?"Shift를 누르고 머리글을 끌어도 이동할 수 있습니다.":line?
              (visible?"숨긴 "+axis+"은 제외합니다.":"숨긴 "+axis+"도 포함합니다.")+" 선택 범위 "+(row?"아래":"오른쪽")+"에 복사합니다.":
              remove?"선택한 셀을 삭제하고 "+(row?"아래":"오른쪽")+" 셀을 당깁니다.":"선택한 크기만큼 빈 셀을 삽입합니다."}
          </strong>
          <p>적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다.</p>
        </div>
        {(error||invalid)&&<p role="alert" className="text-red-700">{error||invalid}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-5 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={busy} onClick={close}>취소</button>
        <button className={"rounded-md px-4 py-2 text-white disabled:opacity-40 "+(remove?"bg-red-700":"bg-[#1b3c73]")} disabled={!!invalid||busy||saving}>
          {remove?"삭제":"적용"}
        </button>
      </footer>
    </form>
  </dialog>;
}
