import {useRef,useState,type KeyboardEvent} from "react";
import {useModalFocus} from "./useOfficeFocus";
import type {XlsxAsyncEditorApi,XlsxPluginSelection} from "@betteroffice/xlsx-react";
import {rectangle,selectionText,type Rect} from "../adapters/office/xlsxRangeEdit.js";

const actions={
  fill:"같은 값 입력", row:"행 전체 내용 지우기", column:"열 전체 내용 지우기",
  format:"셀 서식 지우기", note:"메모 지우기", link:"링크 지우기"
};
export type RangeAction=keyof typeof actions;
export type RangeDraft={
  api:XlsxAsyncEditorApi; version:string; sheetId:string; name:string; range:string; text:string; caret:number;
};

export async function rangeShortcut(event:KeyboardEvent<HTMLDivElement>,api:XlsxAsyncEditorApi,
  current:()=>XlsxPluginSelection,show:(draft:RangeDraft)=>void) {
  if (event.defaultPrevented || event.nativeEvent.isComposing) return;
  const element=event.target;
  const input=element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement;
  if (input && !element.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')) return;
  if (input && ["ArrowLeft","ArrowRight","Home","End"].includes(event.key) && !element.value.startsWith("=")) {
    // Keep the browser's native caret movement (including Shift and RTL).
    event.stopPropagation();
    return;
  }
  const newline=event.altKey && event.key==="Enter";
  if (!newline && !((event.ctrlKey || event.metaKey) && event.key==="Enter")) return;
  event.preventDefault();
  event.stopPropagation();
  // Flush queued navigation before reading the plugin selection. A rapid
  // Shift+Arrow followed by Ctrl+Enter can otherwise use the previous extent.
  if (!input) {
    await api.version();
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
  }
  const selection=current();
  if (!selection?.cells || selection.chartId) throw Error("먼저 편집할 셀을 선택하세요.");
  const {sheetId,cells}=selection;
  let text=input?element.value:"";
  let caret=input?element.selectionStart??text.length:0;
  const end=input?element.selectionEnd??caret:0;
  if (input) {
    // Do not commit the source cell on blur before the range has been confirmed.
    element.dispatchEvent(new window.KeyboardEvent("keydown",{key:"Escape",code:"Escape",bubbles:true,cancelable:true}));
  }
  const range=selectionText(cells);
  const read=await api.readCells({ranges:[{sheetId,range:{kind:"a1",a1:range.split(":")[0]}}]});
  if (!read.ok) throw Error("선택한 셀을 읽을 수 없습니다.");
  const sheet=read.sheets.find(s=>s.sheetId===sheetId);
  if (!sheet?.editable) throw Error("보호되었거나 편집할 수 없는 시트입니다.");
  if (newline) {
    if (!input) {
      const cell=read.ranges[0].cells[0][0];
      if (cell.formula) throw Error("수식은 수식줄에서 편집하세요.");
      text=cell.value.kind==="empty"?"":String(cell.value.value);
      // Preserve text that looks like a formula or begins with an apostrophe.
      if (cell.value.kind==="text" && /^[=']/.test(text)) text="'"+text;
      caret=text.length;
    }
    text=text.slice(0,caret)+"\n"+text.slice(input?end:caret);
    caret++;
  }
  show({api,version:read.version,sheetId,name:sheet.name,range,text,caret});
}

const field="w-full mt-1 rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-blue-700";
export function XlsxRangeEditor({draft,close,apply,saving}:{
  saving:boolean;draft:RangeDraft;close:()=>void;
  apply:(action:RangeAction,area:Rect,text:string)=>Promise<void>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [action,choose]=useState<RangeAction>("fill");
  const [address,setAddress]=useState(draft.range);
  const [value,setValue]=useState(draft.text);
  const [busy,setBusy]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  let rect:Rect|undefined,invalid="";
  try {rect=rectangle(address);} catch(e) {invalid=(e as Error).message;}
  const target=rect && (action==="row"? (rect.top+1)+"~"+(rect.bottom+1)+"행 전체":
    action==="column"?rect.a1.split(":").map(x=>x.replace(/[0-9]/g,"")).join("~")+"열 전체":
      rect.a1+" · "+rect.count.toLocaleString("ko-KR")+"셀");
  async function submit() {
    if (busy || saving || !rect || (action==="fill" && !value)) return;
    setBusy(true);
    fail("");
    try {await apply(action,rect,value);close();}
    catch(e) {fail(e instanceof Error?e.message:"선택 범위를 변경할 수 없습니다.");setBusy(false);}
  }
  return <dialog ref={dialog} aria-label="셀 범위 편집" onCancel={e=>{e.preventDefault();if(!busy)close();}}
    className="m-auto w-[min(440px,94vw)] max-h-[90vh] rounded-xl p-0 bg-white text-slate-800 shadow-2xl backdrop:bg-slate-950/40"
    onKeyDown={e=>{
      e.stopPropagation();
      if ((e.ctrlKey||e.metaKey)&&e.key==="Enter") {e.preventDefault();void submit();}
      if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();
    }}>
    <form onSubmit={e=>{e.preventDefault();void submit();}} onChange={()=>fail("")}>
      <header className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-4">
        <h2 className="shrink-0 text-lg font-bold">셀 범위 편집</h2>
        <span className="truncate rounded-md bg-emerald-50 px-2 py-1 text-xs font-semibold text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={busy} className="min-w-0 space-y-4 p-5 text-sm">
        <label className="block">범위
          <input className={field} value={address} onChange={e=>setAddress(e.target.value)} maxLength={40} autoComplete="off"/>
        </label>
        <label className="block">작업
          <select className={field} value={action} onChange={e=>choose(e.target.value as RangeAction)}>
            {Object.entries(actions).map(([id,title])=><option key={id} value={id}>{title}</option>)}
          </select>
        </label>
        {action==="fill" && <label className="block">입력값
          <textarea data-initial-focus className={field+" resize-y"} rows={3} value={value}
            onFocus={e=>{if(value===draft.text)e.target.setSelectionRange(draft.caret,draft.caret);}}
            onChange={e=>setValue(e.target.value)} placeholder="Enter로 줄바꿈"/>
        </label>}
        {target && <div className="rounded-lg bg-slate-50 p-3 text-xs leading-5" role="status">
          <strong className="block text-sm text-[#1b3c73]">{target}</strong>
          {action==="fill"?"기존 값과 수식을 바꿉니다. Ctrl+Enter로 적용합니다.":
            action==="row" || action==="column"?"숨겨진 셀을 포함해 값과 수식만 지웁니다. 행과 열은 유지됩니다.":
            action==="format"?"값과 수식은 유지하고 기본 서식으로 되돌립니다.":
            "값과 서식은 유지합니다. 편집기를 다시 열어 실행 취소 기록이 초기화됩니다."}
        </div>}
        {(invalid||error) && <p role="alert" className="text-sm text-red-700">{invalid||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-5 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={busy} onClick={close}>취소</button>
        <button className="rounded-md bg-[#1b3c73] px-4 py-2 text-white disabled:opacity-40" disabled={busy||saving||!rect||(action==="fill"&&!value)}>
          {busy?"처리 중":action==="fill"?"적용":"지우기"}
        </button>
      </footer>
    </form>
  </dialog>;
}
