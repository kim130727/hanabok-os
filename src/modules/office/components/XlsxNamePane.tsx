import {useRef,useState} from "react";
import {BookOpen,ChevronLeft,EyeOff,Link2,Plus,Search,TriangleAlert,X} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {useModalFocus} from "./useOfficeFocus";
import {definitionError,type DefinedName,type NameChange,type NameIndex} from "../adapters/office/xlsxDefinedNames.js";

export type NameDraft={api:XlsxAsyncEditorApi;version:string;index:NameIndex;active:number;reference:string;create:boolean};
const field="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-emerald-700";
const primary="inline-flex items-center justify-center gap-1 rounded-md bg-[#076345] px-3 py-2 text-sm font-semibold text-white disabled:opacity-40";
const secondary="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-3 py-2 text-sm font-medium hover:bg-slate-50 disabled:opacity-50";

export function XlsxNamePane({draft,canEdit,saving,close,apply}:{
  draft:NameDraft;canEdit:boolean;saving:boolean;close:()=>void;apply:(change:NameChange)=>Promise<void>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  const {index,active,reference}=draft;
  const {items,sheets}=index;
  const [query,setQuery]=useState("");
  const [includeHidden,setIncludeHidden]=useState(false);
  const [selected,setSelected]=useState<DefinedName|null>(null);
  const [mode,setMode]=useState<"list"|NameChange["action"]>(draft.create?"create":"list");
  const [name,setName]=useState("");
  const [scope,setScope]=useState<number|null>(null);
  const [formula,setFormula]=useState("="+reference);
  const [busy,setBusy]=useState(false);
  const [error,setError]=useState("");
  const scopeName=(i:number|null)=>i===null?"통합 문서":sheets[i]?.name??"시트 없음";
  const editable=canEdit&&!index.locked;
  const readOnly=!editable || !!selected?.readonly;
  const request:NameChange={action:mode==="list"?"create":mode,name,scope,refersTo:formula};
  const problem=mode==="list"||readOnly?"":definitionError(index,request);
  const unchanged=mode==="update" && formula.trim().replace(/^=/,"").trim()===selected?.refersTo;
  const filtered=items.filter(item=>(includeHidden || !item.hidden) &&
    [item.name,scopeName(item.scope),item.refersTo,item.comment].some(s=>s.toLowerCase().includes(query.trim().toLowerCase())));
  const globalNames=new Set(items.filter(n=>n.scope===null).map(n=>n.name.toUpperCase()));
  const effective=(item:DefinedName)=>item.scope===active && globalNames.has(item.name.toUpperCase());
  function edit(item:DefinedName|null) {
    setSelected(item);setMode(item?"update":"create");
    setName(item?.name??"");setScope(item?.scope??null);setFormula("="+(item?.refersTo??reference));setError("");
    requestAnimationFrame(()=>ref.current?.querySelector<HTMLElement>("[data-edit-focus]")?.focus());
  }
  function back() {
    setError("");
    if (mode==="delete") setMode("update");
    else {
      setMode("list");
      requestAnimationFrame(()=>ref.current?.querySelector("input")?.focus());
    }
  }
  async function submit() {
    if (mode==="list" || busy || saving || readOnly || unchanged || problem) return;
    setBusy(true);
    try {await apply(request);close();}
    catch (err) {setError(err instanceof Error?err.message:"변경하지 못했습니다.");setBusy(false);}
  }
  return <dialog ref={ref} aria-label="이름 관리자" onCancel={e=>{e.preventDefault();if(!busy)close();}}
    onKeyDown={e=>{e.stopPropagation();if((e.ctrlKey||e.metaKey)&&e.key==="s")e.preventDefault();}}
    className="fixed inset-y-0 right-0 left-auto m-0 h-dvh max-h-none w-[min(408px,100vw)] max-w-none bg-white p-0 text-slate-800 shadow-2xl backdrop:bg-slate-950/20">
    <div className="flex h-full flex-col text-sm">
      <header className="flex items-center gap-3 border-b border-slate-200 px-5 py-4">
        {mode==="list"?<BookOpen size={21} className="text-emerald-800"/>:
          <button type="button" aria-label="뒤로" disabled={busy} onClick={back}><ChevronLeft size={20}/></button>}
        <h2 className="flex-1 text-lg font-bold">{mode==="list"?"이름 관리자":mode==="create"?"새 이름":mode==="delete"?"이름 삭제":readOnly?"이름 정보":"이름 편집"}</h2>
        <button type="button" aria-label="이름 관리자 닫기" className="rounded p-1 hover:bg-slate-100" disabled={busy} onClick={close}><X size={18}/></button>
      </header>
      {mode==="list"?<>
        <div className="space-y-3 border-b border-slate-200 bg-slate-50 p-4">
          <div className="flex items-center justify-between gap-2">
            <span className="truncate font-medium">현재 시트 · {scopeName(active)}</span>
            <button type="button" data-command="xlsx.863" className={primary+" shrink-0"} disabled={!editable} onClick={()=>edit(null)}><Plus size={15}/>새 이름</button>
          </div>
          <label className="relative block"><Search size={15} className="absolute top-4 left-3 text-slate-500"/>
            <input data-initial-focus aria-label="이름 검색" className={field+" pl-9"} placeholder="이름, 범위, 설명 검색" value={query} onChange={e=>setQuery(e.target.value)}/>
          </label>
          <div className="flex justify-between text-xs">
            <label data-command="xlsx.867" className="flex items-center gap-2">
              <input type="checkbox" checked={includeHidden} onChange={e=>setIncludeHidden(e.target.checked)}/>숨김 이름 포함
            </label>
            <span role="status">{filtered.length}개 표시 · 전체 {items.length}개</span>
          </div>
        </div>
        <ul className="min-h-0 flex-1 divide-y divide-slate-200 overflow-y-auto">
          {filtered.map((item,i)=><li key={i}>
            <button type="button" onClick={()=>edit(item)} className="block w-full space-y-1 px-5 py-3 text-left hover:bg-emerald-50 focus-visible:outline-offset-[-3px]">
              <span className="flex items-center gap-2">
                <strong className="min-w-0 flex-1 truncate">{item.name||"(빈 이름)"}</strong>
                {item.hidden&&<EyeOff aria-label="숨김" size={15}/>}
                {item.external&&<Link2 aria-label="외부 참조" size={15}/>}
                <span className="max-w-[46%] truncate rounded bg-slate-100 px-2 py-1 text-xs text-slate-700">{scopeName(item.scope)}</span>
              </span>
              <span className="block truncate font-mono text-xs text-slate-600">={item.refersTo}</span>
              {effective(item)&&<span data-command="xlsx.862" className="block text-xs font-semibold text-emerald-800">현재 시트에서 우선 적용</span>}
              {item.warning&&<span data-command="xlsx.870" className="flex items-center gap-1 text-xs text-amber-800"><TriangleAlert size={14}/>{item.warning}</span>}
            </button>
          </li>)}
          {!filtered.length&&<li className="p-6 text-center text-slate-600">{items.length?"조건에 맞는 이름이 없습니다.":"정의된 이름이 없습니다."}</li>}
        </ul>
        <p className="border-t border-slate-200 px-5 py-3 text-xs leading-5 text-slate-600 break-keep">같은 이름이 있으면 현재 시트의 정의가 우선합니다. 숨김·외부 이름은 읽기 전용입니다.</p>
      </>:<form className="flex min-h-0 flex-1 flex-col" onSubmit={e=>{e.preventDefault();void submit();}} onChange={()=>setError("")}>
        <fieldset disabled={busy} className="min-h-0 flex-1 space-y-4 overflow-y-auto p-5">
          <label className="block font-semibold">정의 이름
            <input data-edit-focus={mode==="create"?true:undefined} data-initial-focus className={field} readOnly={mode!=="create"} value={name} onChange={e=>setName(e.target.value)} placeholder="예: 매출합계"/>
          </label>
          <label className="block font-semibold">적용 범위
            <select className={field} disabled={mode!=="create"} value={scope??""} onChange={e=>setScope(e.target.value===""?null:Number(e.target.value))}>
              <option value="">통합 문서</option>
              {sheets.map((s,i)=>(s.visible||i===scope)&&<option key={i} value={i}>{s.name}</option>)}
            </select>
          </label>
          <label className="block font-semibold">참조 범위 또는 수식
            <textarea data-command="xlsx.866" data-edit-focus={mode==="update"?true:undefined} className={field+" font-mono font-normal"} rows={3} readOnly={readOnly||mode==="delete"} value={formula} onChange={e=>setFormula(e.target.value)}/>
          </label>
          {!readOnly&&mode!=="delete"&&<button type="button" data-command="xlsx.865" className={secondary} onClick={()=>{setFormula("="+reference);setError("");}}>선택한 범위 사용</button>}
          {selected?.comment&&<div className="break-words rounded-md bg-slate-100 p-3"><strong>설명</strong><p>{selected.comment}</p></div>}
          <p className="rounded-md bg-slate-50 p-3 text-xs leading-5 text-slate-700">
            {readOnly?"이 이름은 읽기 전용입니다.":mode==="delete"?"삭제하면 이 이름을 사용하는 수식에 #NAME? 오류가 생기거나 통합 문서 이름이 대신 적용될 수 있습니다.":"시트 이름과 절대 주소를 권장합니다. 적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다."}
          </p>
          {(error||selected?.warning||problem)&&<p role="alert" data-command="xlsx.870" className="break-words text-sm text-red-700">{error||problem||selected?.warning}</p>}
        </fieldset>
        <footer className="flex items-center justify-end gap-2 border-t border-slate-200 px-5 py-4">
          {mode==="update"&&!readOnly&&<button type="button" data-command="xlsx.864" className="mr-auto font-semibold text-red-700" disabled={busy} onClick={()=>{setMode("delete");setError("");}}>이름 삭제</button>}
          <button type="button" className={secondary} disabled={busy} onClick={back}>{readOnly?"목록":"취소"}</button>
          {!readOnly&&<button type="submit" disabled={busy||saving||unchanged||!!problem} className={primary}>{mode==="delete"?"삭제 확인":"적용"}</button>}
        </footer>
      </form>}
    </div>
  </dialog>;
}
