import {useRef,useState} from "react";
import {PanelRight, X} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {tableHeaderError,type TableMode,type TableInfo,type TableRequest} from "../adapters/office/xlsxStructuredTable.js";
import {columnName} from "../adapters/office/xlsxDimensions.js";
import {useModalFocus} from "./useOfficeFocus";

export type TableDraft={api:XlsxAsyncEditorApi;version:string;info:TableInfo;index:number};
const modes:readonly [TableMode,string,string][]=[
  ["rows","아래 행 확장","xlsx.1041"],["column","오른쪽 열 확장","xlsx.1042"],
  ["rename","열 이름 변경","xlsx.1044"],["delete","열 삭제","xlsx.1045"],
  ["count","총계 · COUNT","xlsx.1046"],["average","총계 · AVERAGE","xlsx.1047"],
  ["min","총계 · MIN","xlsx.1048"],["max","총계 · MAX","xlsx.1048"],
  ["custom","총계 · 사용자 수식","xlsx.1049"],["unfilter","표 필터 제거","xlsx.1050"]
];
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const label="block text-xs font-semibold";
export function XlsxTablePane({draft,apply,close,busy}:{
  draft:TableDraft;apply:(request:TableRequest)=>Promise<void>;close:()=>void;busy:boolean;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const {info}=draft,{columns,area}=info;
  const [mode,choose]=useState<TableMode>("rename");
  const [index,setIndex]=useState(draft.index);
  const [header,setHeader]=useState(columns[index]);
  const [formula,setFormula]=useState("");
  const [count,setCount]=useState("1");
  const [confirm,setConfirm]=useState(false);
  const [working,setWorking]=useState(false),[error,fail]=useState("");
  useModalFocus(dialog);
  const rows=mode==="rows",column=mode==="column",drop=mode==="delete",rename=mode==="rename";
  const total=["count","min","max","average","custom"].includes(mode);
  const end=area.bottom+1+(rows?Number(count):total && !info.totals?1:0);
  const right=area.right+1+(column?1:drop?-1:0);
  const issue=rename || (column && header.trim())?tableHeaderError(columns,rename?index:-1,header):
    rows && info.totals?"총계 행이 있는 표는 아래로 확장할 수 없습니다.":
    drop && columns.length===1?"마지막 열은 삭제할 수 없습니다.":
    mode==="unfilter" && !info.filtered?"제거할 표 필터가 없습니다.":"";
  const valid=!issue && !(drop && !confirm) && !(rename && header.trim()===columns[index]) &&
    !(mode==="custom" && !formula.trim()) && !(rows && (!Number.isInteger(+count)||+count<1));
  async function submit() {
    if (!valid || busy || working) return;
    setWorking(true);
    try {
      await apply({mode,index,table:info.name,range:area.a1,header,formula,count:rows?Number(count):1});
      close();
    } catch(e) {fail(e instanceof Error?e.message:"표를 변경할 수 없습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="표 구조" onCancel={e=>{e.preventDefault();if(!working)close();}}
    onKeyDown={e=>{e.stopPropagation();if((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="my-auto ml-auto mr-0 w-[min(390px,96vw)] rounded-l-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/25">
    <form className="flex max-h-[94vh] min-h-[min(520px,90vh)] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <PanelRight size={18} className="text-emerald-700"/>표 구조
        <button type="button" aria-label="닫기" className="ml-auto rounded p-1 hover:bg-slate-100" disabled={working} onClick={close}><X size={17}/></button>
      </header>
      <fieldset className="min-h-0 min-w-0 flex-1 space-y-4 overflow-auto px-4 py-4 text-sm" disabled={working} onChange={()=>fail("")}>
        <section className="rounded-lg bg-emerald-50 p-3 text-xs leading-5 text-emerald-950" aria-live="polite">
          <strong className="block break-all text-sm">{info.name}</strong>
          <p className="break-all">{info.sheet} · {area.a1} · 데이터 {area.rows-1-info.totals}행</p>
          {(rows||column||drop||(total&&!info.totals))&&valid&&<p>변경 범위 {columnName(area.left+1)}{area.top+1}:{columnName(right)}{end}</p>}
        </section>
        <label className={label}>표 작업
          <select className={field} value={mode} onChange={e=>{
            const value=e.target.value as TableMode;
            choose(value);setConfirm(false);setHeader(value==="rename"?columns[index]:"");
          }}>
            {modes.map(([id,text,command])=><option key={id} value={id} data-command={command}>{text}</option>)}
          </select>
        </label>
        {(rename||drop||total)&&<label className={label}>대상 열
          <select className={field} value={index} onChange={e=>{
            const i=Number(e.target.value);setIndex(i);setHeader(columns[i]);setConfirm(false);
          }}>
            {columns.map((name,i)=><option key={name} value={i}>{columnName(area.left+i+1)} · {name}</option>)}
          </select>
        </label>}
        {rows&&<label className={label}>확장할 행 수
          <input type="number" className={field} min={1} max={4096} required value={count} onChange={e=>setCount(e.target.value)}/>
        </label>}
        {(column||rename)&&<label className={label}>새 열 이름{column?" (선택)":""}
          <input className={field} data-command="xlsx.1043" value={header} required={rename} maxLength={255}
            placeholder={column?"기존 머리글 또는 자동 이름":""} onChange={e=>setHeader(e.target.value)}/>
        </label>}
        {mode==="custom"&&<label className={label}>총계 수식
          <input className={field} required value={formula} placeholder={"=SUM("+info.name+"["+columns[index]+"])*2"}
            onChange={e=>setFormula(e.target.value)}/>
        </label>}
        {drop&&<label className="flex items-start gap-2 rounded-md bg-red-50 p-3 text-xs leading-5 text-red-800">
          <input type="checkbox" className="mt-1" checked={confirm} onChange={e=>setConfirm(e.target.checked)}/>
          열과 데이터를 삭제합니다. 이 열의 구조화 참조가 #REF!로 바뀌는 것을 확인했습니다.
        </label>}
        <div className="space-y-2 text-xs leading-5 text-slate-600">
          {rename&&<p>표 머리글과 다른 시트에서 이 열을 참조하는 구조화 수식을 함께 변경합니다.</p>}
          {(rows||column)&&<p>표 바로 아래나 오른쪽의 빈 영역에 새 값을 입력하면 저장할 때 자동 확장합니다. 여기서 적용하면 인접한 기존 값도 표에 포함합니다.</p>}
          {total&&<p>총계 행이 없으면 표 아래 빈 행을 사용합니다. 기존 총계가 있으면 선택한 열의 총계만 교체합니다.{mode==="count"?" 숫자만 셉니다.":""}</p>}
          {mode==="unfilter"&&<p>선택한 표의 필터와 필터 단추를 제거합니다. 다른 표의 필터는 유지합니다.</p>}
          <p>적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다.</p>
        </div>
        {(issue||error)&&<p role="alert" className="text-sm text-red-700">{issue||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!valid||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":drop?"삭제":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
