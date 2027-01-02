import {useLayoutEffect,useRef,useState} from "react";
import {ArrowLeft,ArrowRight,BookOpen,Copy,CornerDownLeft,FunctionSquare,LocateFixed} from "lucide-react";
import type {XlsxAsyncEditorApi,XlsxPluginSelection} from "@betteroffice/xlsx-react";
import {selectedCell,formulaHelp} from "../adapters/office/xlsxIntegerFunctions";
import {changeSeparator,cycleReference,formulaContext,insertText,sheetReference,traceError,type TraceTarget} from "../adapters/office/xlsxFormulaEditor.js";
import {formulaIssue,originalIntersection} from "../adapters/office/xlsxFormulaSyntax.js";
import {originalOption} from "../adapters/office/xlsxFormulaOptions.js";
import {originalSpill} from "../adapters/office/xlsxSpill.js";
import {useModalFocus} from "./useOfficeFocus";

type Field=HTMLInputElement|HTMLTextAreaElement;
type Mode="open"|"newline"|"reference"|"help";
const tool="inline-flex min-h-8 items-center justify-center gap-1 rounded-md border border-slate-300 bg-white px-2 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-emerald-700 disabled:opacity-40";
function original(formula:string) {
  const spill=originalSpill(formula);
  if (spill) return spill.replace(/^_xlfn\.SINGLE\((.*)\)$/,"@$1").replace(/_xlfn\.ANCHORARRAY\(([^)]+)\)/,"$1#");
  return originalIntersection(originalOption(formula));
}
export async function formulaDraft(api:XlsxAsyncEditorApi,selection:XlsxPluginSelection,field:Field|null,mode:Mode,separator:string) {
  const target=selectedCell(selection);
  const input=field?.value;
  const from=field?.selectionStart??0,to=field?.selectionEnd??from;
  // Reads commit the current inline draft. Capture it before releasing the editor.
  field?.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape",code:"Escape",bubbles:true,cancelable:true}));
  const read=await api.readCells({ranges:[target]});
  if (!read.ok) throw Error("선택한 셀을 읽을 수 없습니다.");
  const sheet=read.sheets.find(s=>s.sheetId===target.sheetId);
  if (!sheet?.editable) throw Error("편집 가능한 셀을 선택하세요.");
  const cell=read.ranges[0].cells[0][0];
  const saved=cell.formula?"="+original(cell.formula):"";
  const entered=input?.startsWith("=") && input!=="="+cell.formula?input:saved||"=";
  const text=changeSeparator(entered,",",separator);
  const start=field?Math.min(from,text.length):text.length;
  const end=field?Math.min(to,text.length):text.length;
  let initial={text,start,end},notice="";
  if (mode==="newline") initial=insertText(text,start,end,"\n");
  if (mode==="reference") {
    try {initial=cycleReference(text,start,end);} catch (e) {notice=(e as Error).message;}
  }
  return {api,target,cell,saved,separator,sheet,sheets:read.sheets.filter(s=>s.visibility==="visible"),
    version:read.version,initial,notice,help:mode==="help"};
}
export type FormulaDraft=Awaited<ReturnType<typeof formulaDraft>>;
export function XlsxFormulaEditor({draft,helpers,saving,close,apply,navigate,onSeparator}:{
  draft:FormulaDraft;helpers:readonly {name:string;desc:string;syntax:string}[];saving:boolean;
  close:()=>void;apply:(value:string)=>Promise<void>;navigate:(target:TraceTarget)=>Promise<void>;
  onSeparator:(separator:string)=>void;
}) {
  const {initial,target,cell,api,version,sheets}=draft;
  const dialog=useRef<HTMLDialogElement>(null);
  const editor=useRef<HTMLTextAreaElement>(null);
  const [text,setText]=useState(initial.text);
  const [selection,setSelection]=useState({start:initial.start,end:initial.end});
  const [separator,setSeparator]=useState(draft.separator);
  const [help,setHelp]=useState(draft.help);
  const [notice,setNotice]=useState(draft.notice);
  const [busy,setBusy]=useState(false);
  const other=sheets.filter(s=>s.sheetId!==target.sheetId);
  const [sheet,choose]=useState(other[0]?.name??"");
  const [address,setAddress]=useState("A1");
  const [replace,confirm]=useState(false);
  const occupied=!cell.formula && cell.value.kind!=="empty";
  const canonical=changeSeparator(text,separator,",");
  const unchanged=canonical===draft.saved;
  const invalid=!text.startsWith("=")?"수식은 = 기호로 시작하세요.":formulaIssue(canonical)?.message;
  const {start,end}=selection;
  const {name,args,index,pair}=formulaContext(text,start,separator);
  const entry=helpers.find(h=>h.name===name);
  const info=entry?{description:entry.desc,syntax:entry.syntax}:formulaHelp(name);
  useModalFocus(dialog);
  useLayoutEffect(()=>editor.current?.setSelectionRange(initial.start,initial.end),[initial]);
  const focus=(a:number,b:number)=>{
    setSelection({start:a,end:b});
    requestAnimationFrame(()=>{editor.current?.focus();editor.current?.setSelectionRange(a,b);});
  };
  function edit(change:()=>typeof initial) {
    try {
      const next=change();
      setNotice("");
      setText(next.text);
      focus(next.start,next.end);
    } catch (e) {setNotice((e as Error).message);}
  }
  function argument(step:number) {
    if (!args.length) return;
    const next=args[(index+step+args.length)%args.length];
    focus(next.start,next.end);
  }
  function toggleReference() {edit(()=>cycleReference(text,start,end));}
  function newline() {edit(()=>insertText(text,start,end,"\n"));}
  function switchSeparator(value:string) {
    setText(changeSeparator(text,separator,value));
    setSeparator(value);
    onSeparator(value);
    focus(start,end);
  }
  async function copy(value:string,label:string) {
    try {await navigator.clipboard.writeText(value);setNotice(label+" 복사 완료");}
    catch {setNotice("클립보드 쓰기 권한을 확인하세요.");}
    focus(start,end);
  }
  async function run(action:()=>Promise<void>) {
    if (busy || saving) return;
    setBusy(true);
    try {await action();close();}
    catch (e) {setBusy(false);setNotice((e as Error).message);}
  }
  async function trace() {
    const result=await traceError(canonical,target.sheetId,target.range.a1,sheets,async ranges=>{
      const read=await api.readCells({ranges});
      if (!read.ok || read.version!==version) throw Error("문서가 변경됐습니다. 셀을 다시 선택하세요.");
      return read.ranges.map(r=>r.cells[0][0]);
    });
    await navigate(result);
  }
  const canApply=!busy&&!saving&&!invalid&&!unchanged&&(!occupied||replace);
  return <dialog ref={dialog} aria-label="수식 편집" onCancel={e=>{e.preventDefault();if (!busy) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(590px,95vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
      <FunctionSquare size={18} className="text-emerald-700"/>수식 편집
      <span className="ml-auto max-w-[55%] truncate rounded bg-emerald-50 px-2 py-1 text-xs font-semibold text-emerald-800">{draft.sheet.name} · {target.range.a1}</span>
    </header>
    <fieldset disabled={busy} className="max-h-[65vh] min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
      <div className="flex flex-wrap items-center gap-1.5">
        <button className={tool} onClick={newline} title="Alt+Enter"><CornerDownLeft size={14}/>줄바꿈</button>
        <button className={tool} onClick={toggleReference}>$ 참조 전환 · F4</button>
        <button className={tool} aria-pressed={help} onClick={()=>setHelp(!help)}><BookOpen size={14}/>도움말</button>
        <select className={tool+" ml-auto"} value={separator} onChange={e=>switchSeparator(e.target.value)} aria-label="인수 구분자">
          <option value=",">쉼표 (,)</option><option value=";">세미콜론 (&#59;)</option>
        </select>
      </div>
      <textarea ref={editor} data-initial-focus aria-label="수식 원문" rows={3} maxLength={8192}
        spellCheck={false} value={text} className="block w-full resize-y rounded-md border border-slate-300 bg-white px-3 py-2 font-mono text-sm leading-6 focus:outline-2 focus:outline-emerald-700"
        onSelect={e=>setSelection({start:e.currentTarget.selectionStart,end:e.currentTarget.selectionEnd})}
        onChange={e=>{setText(e.target.value);setNotice("");}}
        onKeyDown={e=>{
          if (e.nativeEvent.isComposing) return;
          if (e.key==="F4") {e.preventDefault();toggleReference();}
          if (e.key==="F1") {e.preventDefault();setHelp(!help);}
          if (e.key==="Enter" && (e.ctrlKey||e.metaKey)) {e.preventDefault();if (canApply) void run(()=>apply(canonical));}
          if (e.key==="Enter" && e.altKey) {e.preventDefault();newline();}
          if (e.altKey && ["ArrowLeft","ArrowRight"].includes(e.key)) {e.preventDefault();argument(e.key==="ArrowLeft"?-1:1);}
        }}/>
      <div className="space-y-2 rounded-md bg-slate-50 p-2">
        {pair&&<pre aria-label="괄호 짝" className="max-h-20 overflow-auto whitespace-pre-wrap break-all font-mono text-sm">{text.slice(0,pair[0])}<mark className="rounded bg-amber-200 font-bold">{text[pair[0]]}</mark>{text.slice(pair[0]+1,pair[1])}<mark className="rounded bg-amber-200 font-bold">{text[pair[1]]}</mark>{text.slice(pair[1]+1)}</pre>}
        <div className="flex flex-wrap items-center gap-1.5">
          <strong className="mr-auto break-all text-xs text-emerald-800">{name?name+" · 인수 "+(index+1)+" / "+args.length:"함수 안에 커서를 놓으세요."}</strong>
          <button className={tool} disabled={args.length<2} onClick={()=>argument(-1)} title="Alt+←"><ArrowLeft size={13}/>이전 인수</button>
          <button className={tool} disabled={args.length<2} onClick={()=>argument(1)} title="Alt+→">다음 인수<ArrowRight size={13}/></button>
        </div>
        {help&&<div role="note" className="break-words border-t border-slate-200 pt-2 text-xs leading-5">{info?<><code className="block font-semibold">{changeSeparator(info.syntax,",",separator)}</code>{info.description}</>:"함수 안에서 F1로 도움말을 확인하세요. 등록된 함수만 설명이 표시됩니다."}</div>}
      </div>
      {other.length>0&&<div className="flex flex-wrap gap-1.5">
        <select className={tool+" min-w-0 flex-1"} aria-label="참조 시트" value={sheet} onChange={e=>choose(e.target.value)}>
          {other.map(s=><option key={s.sheetId}>{s.name}</option>)}
        </select>
        <input className={tool+" w-24"} aria-label="참조 범위" value={address} onChange={e=>setAddress(e.target.value)}/>
        <button className={tool} onClick={()=>edit(()=>insertText(text,start,end,sheetReference(sheet,address)))}>범위 삽입</button>
      </div>}
      <div className="flex flex-wrap items-center gap-1.5 border-t border-slate-200 pt-3">
        <span className="mr-auto max-w-full truncate text-xs text-slate-600">현재 셀 값 <strong className="text-slate-900">{cell.displayText||"빈 셀"}</strong></span>
        <button className={tool} onClick={()=>void copy(text,"수식")}><Copy size={13}/>수식 복사</button>
        <button className={tool} disabled={!cell.formula} onClick={()=>void copy(cell.displayText,"결과")}>결과 복사</button>
        {cell.value.kind==="error"&&<button className={tool} disabled={!unchanged} onClick={()=>void run(trace)}><LocateFixed size={14}/>오류 셀 이동</button>}
      </div>
      {occupied&&<label className="flex items-center gap-2 text-xs"><input type="checkbox" checked={replace} onChange={e=>confirm(e.target.checked)}/>기존 값을 수식으로 바꾸기</label>}
      {(notice||invalid)&&<p role="status" className="text-xs text-amber-900">{notice||invalid}</p>}
    </fieldset>
    <footer className="flex items-center justify-end gap-2 border-t border-slate-200 px-4 py-3">
      <span className="mr-auto text-xs text-slate-500">Ctrl+Enter 적용</span>
      <button disabled={busy} className={tool} onClick={close}>취소</button>
      <button disabled={!canApply} className="rounded-md bg-emerald-800 px-4 py-2 text-sm font-semibold text-white disabled:opacity-40" onClick={()=>void run(()=>apply(canonical))}>적용</button>
    </footer>
  </dialog>;
}
