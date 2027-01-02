import {useRef,useState} from "react";
import {ArrowUpDown} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {sortPlan,type SortRequest,type SortBy} from "../adapters/office/xlsxSortDetails.js";
import {rectangle} from "../adapters/office/xlsxRangeEdit.js";
import {columnName} from "../adapters/office/xlsxDimensions.js";

import {useModalFocus} from "./useOfficeFocus";

export type SortDraft={api:XlsxAsyncEditorApi;version:string;name:string;range:string;by:SortBy};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const label="block min-w-0 text-xs font-semibold";
function firstKey(range:string,horizontal:boolean) {
  try {
    const area=rectangle(range);
    return horizontal?String(area.top+1):columnName(area.left+1);
  } catch {return "";}
}

export function XlsxSortDialog({draft,apply,close,busy}:{
  draft:SortDraft;apply:(request:SortRequest)=>Promise<void>;close:()=>void;busy:boolean;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [by,setBy]=useState(draft.by);
  const [range,setRange]=useState(draft.range);
  const [key,setKey]=useState(firstKey(draft.range,false));
  const [horizontal,setHorizontal]=useState(false);
  const [header,setHeader]=useState(true);
  const [descending,setDescending]=useState(false);
  const [sample,setSample]=useState("");
  const [list,setList]=useState("");
  const [caseSensitive,setCase]=useState(false),[numericText,setNumbers]=useState(false);
  const [blanksFirst,setBlanks]=useState(false),[errorsFirst,setErrors]=useState(false);
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const visual=by==="cellColor" || by==="fontColor" || by==="icon";
  const request={range,key,by,horizontal,header,descending,sample,list,
    caseSensitive:!visual&&caseSensitive,numericText:by==="value"&&numericText,blanksFirst,errorsFirst};
  let plan:ReturnType<typeof sortPlan>|undefined,issue="";
  if (range && key && (!visual || sample) && (by!=="custom" || list)) {
    try {plan=sortPlan(request);}
    catch(e) {issue=e instanceof Error?e.message:"범위를 확인하세요.";}
  }
  async function submit() {
    if (!plan || busy || working) return;
    setWorking(true);
    try {await apply(request);close();}
    catch(e) {fail(e instanceof Error?e.message:"정렬에 실패했습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="정렬 상세" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <ArrowUpDown size={18} className="text-emerald-700"/>정렬 상세
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={working} onChange={()=>fail("")} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <div className="grid grid-cols-[3fr_2fr] gap-3">
          <label className={label}>정렬 범위
            <input className={field} placeholder="A1:C10" required value={range} onChange={e=>{
              if (!key || key===firstKey(range,horizontal)) setKey(firstKey(e.target.value,horizontal));
              setRange(e.target.value);
            }}/>
          </label>
          <label className={label}>{horizontal?"기준 행":"기준 열"}
            <input className={field} placeholder={horizontal?"1":"A"} required value={key} onChange={e=>setKey(e.target.value)}/>
          </label>
        </div>
        <label className={label}>정렬 방향
          <select className={field} data-command="xlsx.1015" value={horizontal?"across":"down"}
            onChange={e=>{const h=e.target.value==="across";setHorizontal(h);setKey(firstKey(range,h));}}>
            <option value="down">위에서 아래로</option><option value="across">왼쪽에서 오른쪽으로</option>
          </select>
        </label>
        <label className="flex items-center gap-2 text-xs">
          <input type="checkbox" checked={header} onChange={e=>setHeader(e.target.checked)}/>
          {horizontal?"첫 열을 머리글로 유지":"첫 행을 머리글로 유지"}
        </label>
        <div className="grid grid-cols-2 gap-3">
          <label className={label}>정렬 기준
            <select className={field} value={by} onChange={e=>setBy(e.target.value as SortBy)}>
              <option value="value">셀 값</option><option value="cellColor">셀 색상</option>
              <option value="fontColor">글자색</option><option value="icon">아이콘</option>
              <option value="custom">사용자 지정 목록</option>
            </select>
          </label>
          <label className={label}>순서
            <select className={field} value={descending?"last":"first"} onChange={e=>setDescending(e.target.value==="last")}>
              <option value="first">{visual?"일치 항목 먼저":by==="custom"?"목록 순서":"오름차순"}</option>
              <option value="last">{visual?"일치 항목 나중":by==="custom"?"목록 역순":"내림차순"}</option>
            </select>
          </label>
        </div>
        {visual?<label className={label}>같은 {by==="icon"?"아이콘":by==="fontColor"?"글자색":"셀 색상"}을 찾을 기준 셀
          <input className={field} placeholder="A2" value={sample} required onChange={e=>setSample(e.target.value)}/>
        </label>:<>
          {by==="custom"&&<label className={label}>목록 순서 (쉼표 또는 줄바꿈으로 구분)
            <textarea className={field} rows={2} placeholder="높음, 보통, 낮음" value={list} required onChange={e=>setList(e.target.value)}/>
          </label>}
          <div className="grid grid-cols-2 gap-2 text-xs">
            <label><input type="checkbox" data-command="xlsx.1016" checked={caseSensitive} onChange={e=>setCase(e.target.checked)}/> 대소문자 구분</label>
            {by==="value"&&<label><input type="checkbox" data-command="xlsx.1017" checked={numericText} onChange={e=>setNumbers(e.target.checked)}/> 숫자 문자열을 숫자로</label>}
            <label><input type="checkbox" data-command="xlsx.1018" checked={blanksFirst} onChange={e=>setBlanks(e.target.checked)}/> 빈 셀 먼저</label>
            <label><input type="checkbox" data-command="xlsx.1019" checked={errorsFirst} onChange={e=>setErrors(e.target.checked)}/> 오류값 먼저</label>
          </div>
        </>}
        <section className="space-y-1 rounded-lg bg-emerald-50 p-3 text-xs leading-5 text-emerald-950" aria-live="polite">
          {plan&&<p className="break-all font-semibold">정렬 키 {plan.keyRange} · {plan.count}개 {horizontal?"열":"행"} 중 표시된 항목만 이동</p>}
          <p data-command="xlsx.1020">숨긴 {horizontal?"열":"행"}은 제자리에 둡니다. 병합 셀이 포함되면 정렬을 중단합니다.</p>
        </section>
        <p className="text-xs leading-5 text-slate-600">적용하면 선택 범위를 정렬한 뒤 편집기를 다시 엽니다. 실행 취소 기록이 초기화됩니다.</p>
        {(issue||error)&&<p role="alert" className="text-sm text-red-700">{issue||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!plan||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
