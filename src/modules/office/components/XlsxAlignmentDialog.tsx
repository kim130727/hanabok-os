import {useRef,useState} from "react";
import {AlignJustify} from "lucide-react";
import type {CellStyleDraft} from "./XlsxCellStyleDialog";
import type {StylePatch} from "../adapters/office/xlsxCellStyle.js";
import type {MergeInfo,MergeAction,MergeRequest} from "../adapters/office/xlsxMerge.js";
import {useModalFocus} from "./useOfficeFocus";

export type AlignmentDraft=CellStyleDraft & {sheetId:string;merge:MergeInfo;initial?:MergeAction};
const horizontal=[["centerContinuous","선택 영역 가운데"],["justify","양쪽 맞춤"],["distributed","분산 맞춤"],["general","일반"]] as const;
const directions=["문맥에 따라","왼쪽에서 오른쪽","오른쪽에서 왼쪽"];
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const option="inline-flex flex-1 items-center justify-center gap-1 rounded-md border border-slate-300 px-2 py-2 text-xs font-semibold hover:bg-slate-50 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900";
export function XlsxAlignmentDialog({draft,busy,close,apply,select}:{
  draft:AlignmentDraft;busy:boolean;close:()=>void;apply:(patch:StylePatch|MergeRequest)=>Promise<void>;select:()=>Promise<void>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const {info,merge,initial}=draft;
  const [patch,update]=useState<StylePatch>({});
  const [action,setAction]=useState<MergeAction|"">(initial??"");
  const [target,setTarget]=useState("");
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const blocked=action==="merge"?(merge.warning || (merge.merged || merge.multiple?"기존 병합 영역과 겹칩니다.":
    !draft.range.includes(":")?"병합할 셀을 두 개 이상 선택하세요.":"")):
    (action==="copy"||action==="unmerge")&&!merge.exact?"병합 영역 전체를 하나만 선택하세요.":"";
  const needsTarget=action==="copy"||action==="row"||action==="column";
  const changed=action?(!needsTarget||!!target.trim())&&!blocked:Object.values(patch).some(v=>v!==undefined);
  const mode=patch.horizontal??info.horizontal;
  const rtl=(patch.readingOrder??info.readingOrder)===2;
  function change(value:StylePatch) {update({...patch,...value});fail("");}
  function choose(value:typeof action) {setAction(value);setTarget("");fail("");}
  function reset() {update({});choose("");}
  async function submit(jump=false) {
    if (working||busy||(!jump&&!changed)) return;
    setWorking(true);
    try {
      if (jump) await select();
      else await apply(action?{action,destination:target.trim()}:patch);
      close();
    } catch(e) {fail(e instanceof Error?e.message:"작업을 완료할 수 없습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="맞춤과 병합" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <AlignJustify size={18} className="text-emerald-700"/>맞춤과 병합
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name} · {draft.range}</span>
      </header>
      <fieldset disabled={working} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <label className="block text-xs font-semibold">작업
          <select className={field} value={action} onChange={e=>choose(e.target.value as typeof action)}>
            <option value="">셀 맞춤</option>
            <option value="merge" data-command="xlsx.967">셀 병합</option>
            <option value="unmerge">병합 해제</option>
            <option value="copy" data-command="xlsx.969">병합 영역 복사</option>
            <option value="row" data-command="xlsx.970">빈 행 삽입</option>
            <option value="column" data-command="xlsx.970">빈 열 삽입</option>
          </select>
        </label>
        {merge.merged && <div className="flex items-center justify-between gap-2 rounded-md bg-emerald-50 p-2 text-xs text-emerald-900">
          <strong>병합 영역 · {merge.merged}</strong>
          <button type="button" className="rounded border border-emerald-700 px-2 py-1.5 font-semibold"
            data-command="xlsx.968" disabled={busy||working} onClick={()=>void submit(true)}>전체 선택</button>
        </div>}
        {merge.multiple && <p className="text-xs">선택 범위에 병합 영역이 여러 개 있습니다.</p>}
        {!action && <>
          <section aria-label="첫 셀 기준 맞춤 미리보기" className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <p className="mb-2 text-xs text-slate-600">{info.address} 기준 미리보기</p>
            <div dir={rtl?"rtl":"ltr"} className="grid h-16 grid-cols-3 divide-x divide-slate-200 rounded border border-slate-300 bg-white">
              <div className={"flex flex-col px-1 "+((patch.vertical??info.vertical)==="distributed"?"justify-around":"justify-center")+
                (mode==="centerContinuous"?" col-span-3 text-center":"")}>
                <span className={(patch.shrinkToFit??info.shrinkToFit)?"text-[10px]":"text-xs"}>
                  <span className={mode==="distributed"||mode==="justify"?"flex justify-between":""}><span>매출 </span><span>현황</span></span>
                </span>
              </div>
              {mode!=="centerContinuous"&&<><div/><div/></>}
            </div>
          </section>
          <div className="grid grid-cols-2 gap-1.5">
            {horizontal.map(([value,label],i)=><button type="button" key={value} className={option}
              data-command={i<3?"xlsx."+(961+i):undefined} aria-pressed={mode===value} onClick={()=>change({horizontal:value})}>{label}</button>)}
          </div>
          <label className="flex items-center gap-2 text-xs font-semibold">
            <input type="checkbox" className="accent-emerald-700" data-command="xlsx.964" checked={patch.shrinkToFit??info.shrinkToFit}
              onChange={e=>change({shrinkToFit:e.target.checked})}/>텍스트 축소 맞춤
          </label>
          {patch.shrinkToFit&&<p className="text-xs text-slate-600">축소 맞춤을 켜면 자동 줄 바꿈을 해제합니다.</p>}
          <div className="grid grid-cols-2 gap-2 text-xs font-semibold">
            <label>세로 맞춤
              <select className={field} data-command="xlsx.965" value={patch.vertical??""}
                onChange={e=>change({vertical:(e.target.value||undefined) as StylePatch["vertical"]})}>
                <option value="">유지{info.vertical==="distributed"?" · 분산":""}</option>
                <option value="distributed">분산</option><option value="top">위쪽</option><option value="center">가운데</option><option value="bottom">아래쪽</option>
              </select>
            </label>
            <label>읽기 방향
              <select className={field} data-command="xlsx.966" value={patch.readingOrder??""}
                onChange={e=>change({readingOrder:e.target.value===""?undefined:Number(e.target.value) as 0|1|2})}>
                <option value="">유지 · {directions[info.readingOrder]}</option>
                {directions.map((label,i)=><option key={i} value={i}>{label}</option>)}
              </select>
            </label>
          </div>
          {mode==="centerContinuous"&&<p className="text-xs text-slate-600">병합하지 않고 각 행의 빈 셀에 걸쳐 가운데로 맞춥니다.</p>}
        </>}
        {needsTarget && <label className="block text-xs font-semibold">
          {action==="copy"?"복사할 위치의 왼쪽 위 셀":action==="row"?"이 행 앞에 삽입":"이 열 앞에 삽입"}
          <input className={field} value={target} onChange={e=>{setTarget(e.target.value);fail("");}}
            placeholder={action==="row"?"6":action==="column"?"H":"K5"} required/>
        </label>}
        {action && <p className="rounded-md bg-slate-50 p-3 text-sm leading-6">
          {action==="copy"?"같은 시트의 빈 영역에 값과 셀 서식, 병합 크기를 복사합니다. 수식이나 대상 셀의 값·서식이 있으면 중단합니다.":
            action==="merge"?"왼쪽 위 셀의 값을 유지합니다. 나머지 셀에 값이나 수식이 있으면 병합을 중단합니다.":
            action==="unmerge"?"왼쪽 위 셀의 내용과 기존 서식을 유지하고 병합을 해제합니다.":
            "빈 줄 하나를 삽입합니다. 병합 영역 안에 삽입하면 범위가 늘어나고 앞에 삽입하면 영역이 이동합니다."}
        </p>}
        {blocked && <p role="alert" className="rounded-md bg-amber-50 p-3 text-sm text-amber-900">{blocked}</p>}
        <p className="text-xs leading-5 text-slate-600">적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다. 일부 효과는 Excel에서 확인하세요.</p>
        {error&&<p role="alert" className="text-sm text-red-700">{error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="mr-auto text-xs text-slate-600" disabled={working} onClick={reset}>선택 초기화</button>
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!changed||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
