import {useMemo,useRef,useState} from "react";
import {Filter} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {filterDates,visibleText,filterPlan,filterModes,comparisons,type FilterRequest,type FilterMode,type FilterTest,type CompareOp} from "../adapters/office/xlsxAdvancedFilter.js";
import {rectangle} from "../adapters/office/xlsxRangeEdit.js";
import {columnName} from "../adapters/office/xlsxDimensions.js";
import {useModalFocus} from "./useOfficeFocus";

export type FilterDraft={bytes:Uint8Array;api:XlsxAsyncEditorApi;version:string;name:string;range:string;mode:FilterMode;key:string};
export type FilterTools={modes:typeof filterModes;open:(mode:FilterMode)=>void};
const help:Record<FilterMode,string>={
  blank:"값이 없는 행만 표시합니다. 숫자 0은 빈 셀에 포함하지 않습니다.",
  nonblank:"숫자 0을 포함해 값이 있는 행만 표시합니다.",
  and:"같은 열에서 두 조건을 모두 만족하는 행만 표시합니다.",
  or:"같은 열에서 둘 중 하나 이상을 만족하는 행을 표시합니다.",
  top:"가장 큰 숫자부터 선택합니다. 경계에서 같은 값은 모두 표시합니다.",
  bottom:"가장 작은 숫자부터 선택합니다. 경계에서 같은 값은 모두 표시합니다.",
  percent:"숫자 개수에 비율을 곱하고 소수점을 버립니다. 최소 한 개와 경계의 동점을 포함합니다.",
  average:"기준 열의 숫자 평균보다 큰 값만 표시합니다.",
  color:"기준 셀과 같은 단색 채우기가 있는 행만 표시합니다.",
  icon:"기준 열 전체에 적용한 아이콘 집합에서 같은 아이콘을 찾습니다.",
  today:"이 기기의 오늘 날짜에 해당하는 행을 표시합니다. 시각은 무시합니다.",
  yesterday:"어제 0시부터 오늘 0시 직전까지의 행을 표시합니다.",
  thisWeek:"이번 주 일요일부터 토요일까지의 행을 표시합니다.",
  lastMonth:"지난달 첫날부터 마지막 날까지의 행을 표시합니다.",
  thisQuarter:"1월, 4월, 7월, 10월에 시작하는 분기 중 현재 분기를 표시합니다.",
  thisYear:"올해 1월 1일부터 12월 31일까지의 행을 표시합니다.",
  dateGroup:"연도나 월을 펼쳐 날짜를 선택하세요. 선택한 그룹 중 하나에 속하면 표시합니다.",
  reapply:"현재 값과 오늘 날짜를 기준으로 모든 열의 조건을 다시 계산합니다.",
  clearColumn:"기준 열의 조건만 해제합니다. 다른 열의 조건은 유지합니다.",
  copy:"머리글을 포함해 표시된 셀 값만 탭으로 구분해 복사합니다. 숨긴 행과 열은 제외합니다.",
  clear:"이 고급 필터가 숨긴 행만 다시 표시합니다. 필터 단추와 정렬 정보는 유지합니다."
};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const label="block min-w-0 text-xs font-semibold";
function firstKey(range:string) {
  try {return columnName(rectangle(range).left+1);}
  catch {return "";}
}
function TestFields({number,test,set}:{number:number;test:FilterTest;set:(value:FilterTest)=>void}) {
  return <div className="grid grid-cols-2 gap-3">
    <label className={label}>조건 {number}
      <select className={field} value={test.op} onChange={e=>set({...test,op:e.target.value as CompareOp})}>
        {comparisons.map(([op,text])=><option key={op} value={op}>{text}</option>)}
      </select>
    </label>
    <label className={label}>비교값 {number}
      <input className={field} required maxLength={255} value={test.value} onChange={e=>set({...test,value:e.target.value})}/>
    </label>
  </div>;
}
function DateTree({days,groups,change}:{days:string[];groups:string[];change:(value:string[])=>void}) {
  const tree=new Map<string,Map<string,string[]>>();
  for (const date of days) {
    const year=date.slice(0,4),month=date.slice(0,7);
    if (!tree.has(year)) tree.set(year,new Map());
    const months=tree.get(year)!;
    if (!months.has(month)) months.set(month,[]);
    months.get(month)!.push(date);
  }
  const selected=new Set(groups);
  function check(id:string,title:string) {
    const year=id.slice(0,4),month=id.slice(0,7);
    const checked=selected.has(year)||selected.has(month)||selected.has(id);
    const partial=!checked && groups.some(key=>key.startsWith(id+"-"));
    function toggle() {
      const next=groups.filter(key=>!key.startsWith(id) && !id.startsWith(key));
      if (!checked) next.push(id);
      else {
        // When deselecting a child, keep the other branches of its parent.
        if (selected.has(year) && id!==year)
          for (const key of tree.get(year)!.keys()) if (key!==month) next.push(key);
        if ((selected.has(year)||selected.has(month)) && id!==month)
          for (const key of tree.get(year)!.get(month)!) if (key!==id) next.push(key);
      }
      change(next);
    }
    return <label className="inline-flex cursor-pointer items-center gap-2 py-1">
      <input type="checkbox" className="accent-emerald-700" aria-label={id} checked={checked}
        ref={node=>{if(node) node.indeterminate=partial;}} onChange={toggle}/>{title}
    </label>;
  }
  return <div role="group" aria-label="날짜 그룹" className="max-h-52 overflow-auto rounded-md border border-slate-200 px-3 py-2">
    {[...tree].map(([year,months])=><details key={year}>
      <summary className="cursor-pointer font-semibold">{check(year,year+"년")}</summary>
      {[...months].map(([month,dates])=><details className="pl-5" key={month}>
        <summary className="cursor-pointer">{check(month,Number(month.slice(5))+"월")}</summary>
        <div className="flex flex-wrap gap-x-3 pl-5">
          {dates.map(date=><span key={date}>{check(date,Number(date.slice(8))+"일")}</span>)}
        </div>
      </details>)}
    </details>)}
  </div>;
}
export function XlsxFilterDialog({draft,apply,copy,close,busy}:{
  copy:(text:string)=>Promise<void>;
  draft:FilterDraft;apply:(request:FilterRequest)=>Promise<void>;close:()=>void;busy:boolean;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [mode,choose]=useState(draft.mode);
  const [range,setRange]=useState(draft.range);
  const [key,setKey]=useState(draft.key);
  const [first,setFirst]=useState<FilterTest>({op:"greaterThanOrEqual",value:""});
  const [second,setSecond]=useState<FilterTest>({op:"lessThan",value:""});
  const [sample,setSample]=useState(""),[amount,setAmount]=useState("10");
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const [groups,setGroups]=useState<string[]>([]);
  const whole=["clear","reapply","copy"].includes(mode);
  const request={range,key,mode,groups,sample,amount:Number(amount),first,second};
  const visual=mode==="color" || mode==="icon",pair=mode==="and" || mode==="or";
  let plan:ReturnType<typeof filterPlan>|undefined,issue="";
  if (range && (key || whole) && (!visual || sample) && (!pair || (first.value && second.value))) {
    try {plan=filterPlan(request);}
    catch(e) {issue=e instanceof Error?e.message:"범위를 확인하세요.";}
  }
  const valid=!!plan;
  const tree=useMemo(()=>{
    if (mode!=="dateGroup" || !valid) return null;
    try {
      const days=filterDates(draft.bytes,draft.name,{mode,range,key});
      return {days,warning:days.length?"":"이 열에서 날짜를 찾지 못했습니다."};
    } catch(e) {return {days:[],warning:e instanceof Error?e.message:"날짜를 확인하세요."};}
  },[mode,valid,draft,range,key]);
  if (tree?.warning) issue=tree.warning;
  const ready=valid && !issue && (!tree || groups.length>0);
  async function submit() {
    if (!ready || busy || working) return;
    setWorking(true);
    try {
      if (mode==="copy") await copy(visibleText(draft.bytes,draft.name,request));
      else await apply(request);
      close();
    }
    catch(e) {fail(e instanceof Error?e.message:"필터 적용에 실패했습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="고급 필터" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <Filter size={18} className="text-emerald-700"/>고급 필터
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name}</span>
      </header>
      <fieldset disabled={working} onChange={()=>fail("")} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <div className="grid grid-cols-[3fr_2fr] gap-3">
          <label className={label}>필터 범위 (머리글 포함)
            <input className={field} placeholder="A1:C10" required value={range} onChange={e=>{
              if (!key || key===firstKey(range)) setKey(firstKey(e.target.value));
              setGroups([]);
              setRange(e.target.value);
            }}/>
          </label>
          <label className={label}>기준 열
            <input className={field} disabled={whole} placeholder="B" required value={key} onChange={e=>{setGroups([]);setKey(e.target.value);}}/>
          </label>
        </div>
        <label className={label}>필터 방식
          <select className={field} value={mode} onChange={e=>choose(e.target.value as FilterMode)}>
            {filterModes.map(([id,text])=><option key={id} value={id}>{text}</option>)}
            <option value="clear">고급 필터 해제</option>
          </select>
        </label>
        {tree && tree.days.length>0 && <DateTree days={tree.days} groups={groups} change={setGroups}/>}
        {pair&&<>
          <TestFields number={1} test={first} set={setFirst}/>
          <TestFields number={2} test={second} set={setSecond}/>
        </>}
        {visual&&<label className={label}>기준 셀
          <input className={field} placeholder="B2" required value={sample} onChange={e=>setSample(e.target.value)}/>
        </label>}
        {["top","bottom","percent"].includes(mode)&&<label className={label}>{mode==="percent"?"상위 비율 (%)":"항목 수"}
          <input className={field} type="number" min={1} step={1} max={mode==="percent"?100:500}
            required value={amount} onChange={e=>setAmount(e.target.value)}/>
        </label>}
        <section className="space-y-1 rounded-lg bg-emerald-50 p-3 text-xs leading-5 text-emerald-950" aria-live="polite">
          {plan&&<p className="break-all font-semibold">{whole?plan.area.a1:plan.keyRange} · 데이터 {plan.area.rows-1}행</p>}
          <p>{help[mode]}</p>
        </section>
        {mode!=="copy"&&<p className="text-xs leading-5 text-slate-600">여러 열의 조건을 모두 만족하는 행만 표시합니다. 적용하면 실행 취소 기록이 초기화됩니다.</p>}
        {(issue||error)&&<p role="alert" className="text-sm text-red-700">{issue||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!ready||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":mode==="copy"?"복사":mode==="clear"||mode==="clearColumn"?"해제":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
