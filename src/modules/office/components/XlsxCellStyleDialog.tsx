import {useRef,useState} from "react";
import {Check,LayoutGrid,Subscript,Superscript} from "lucide-react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {shade,type StyleInfo,type StylePatch} from "../adapters/office/xlsxCellStyle.js";
import {useModalFocus} from "./useOfficeFocus";

export type CellStyleDraft={api:XlsxAsyncEditorApi;version:string;name:string;range:string;info:StyleInfo};
const names=["배경 1","텍스트 1","배경 2","텍스트 2","강조 1","강조 2","강조 3","강조 4","강조 5","강조 6"];
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const option="inline-flex flex-1 items-center justify-center gap-1 rounded-md border border-slate-300 px-2 py-2 text-xs font-semibold hover:bg-slate-50 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900";
export function XlsxCellStyleDialog({draft,busy,close,apply}:{
  draft:CellStyleDraft;busy:boolean;close:()=>void;apply:(patch:StylePatch)=>Promise<void>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [patch,update]=useState<StylePatch>({});
  const [error,fail]=useState("");
  const [working,setWorking]=useState(false);
  const {info}=draft;
  const {theme}=info;
  const color=patch.fill??info.colorIndex;
  const tint=patch.tint??info.tint;
  const preview=shade(theme.colors[color],tint);
  const dark=preview!=="transparent" && [0.299,0.587,0.114].reduce((n,w,i)=>n+w*parseInt(preview.slice(i*2+1,i*2+3),16),0)<128;
  const font=patch.scheme?theme[patch.scheme]:info.font;
  const script=patch.script??info.script;
  const underline=patch.underline??info.underline;
  const changed=Object.values(patch).some(v=>v!==undefined&&v!==false);
  useModalFocus(dialog);
  function change(values:StylePatch) {
    update(old=>({...old,...values}));
    fail("");
  }
  async function submit() {
    if (!changed || busy || working) return;
    setWorking(true);
    try {await apply(patch);close();}
    catch (e) {fail(e instanceof Error?e.message:"스타일을 적용할 수 없습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="셀 스타일" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(470px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <LayoutGrid size={18} className="text-emerald-700"/>셀 스타일
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name} · {draft.range}</span>
      </header>
      <fieldset disabled={working} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <section className="flex items-center gap-3 rounded-lg border border-slate-200 p-2.5" aria-label="스타일 미리보기">
          <div className="flex h-14 w-28 shrink-0 items-center justify-center rounded-md border border-slate-200 text-xl"
            style={{fontFamily:font,backgroundColor:preview,color:dark?"white":"#0f172a"}}>
            <span style={{textDecoration:underline==="none"?"none":underline.startsWith("double")?"underline double":"underline",textUnderlineOffset:"5px"}}>
              {script==="superscript"?<>x<sup>2</sup></>:script==="subscript"?<>H<sub>2</sub>O</>:"Aa 12"}
            </span>
          </div>
          <div className="min-w-0 text-xs leading-5 text-slate-600">
            <strong className="block truncate text-sm text-slate-900">{font||"기본 글꼴"}</strong>
            {info.address} 기준 · 변경한 속성만 적용
            {(info.outline||info.shadow)&&<p>{[info.outline&&"윤곽",info.shadow&&"그림자"].filter(Boolean).join(" · ")} 유지</p>}
          </div>
        </section>
        <div className="grid grid-cols-2 gap-2">
          <label className="min-w-0 text-xs font-semibold">테마 글꼴
            <select data-initial-focus className={field} data-command="xlsx.941" value={patch.scheme??""}
              onChange={e=>change({scheme:e.target.value as StylePatch["scheme"]||undefined})}>
              <option value="">변경 안 함</option>
              <option value="major" disabled={!theme.major}>제목 · {theme.major}</option>
              <option value="minor" disabled={!theme.minor}>본문 · {theme.minor}</option>
            </select>
          </label>
          <label className="min-w-0 text-xs font-semibold">회계 밑줄
            <select className={field} data-command="xlsx.945" value={patch.underline??""}
              onChange={e=>change({underline:e.target.value as StylePatch["underline"]||undefined})}>
              <option value="">변경 안 함</option>
              <option value="singleAccounting">회계 한 줄</option>
              <option value="doubleAccounting">회계 두 줄</option>
              <option value="none">밑줄 해제</option>
            </select>
          </label>
        </div>
        <div role="group" aria-label="글자 위치" className="flex gap-1.5">
          {(["baseline","superscript","subscript"] as const).map((v,i)=>
            <button type="button" key={v} data-command={[undefined,"xlsx.943","xlsx.944"][i]}
              className={option} aria-pressed={patch.script===v} onClick={()=>change({script:patch.script===v?undefined:v})}>
              {i===1?<Superscript size={14}/>:i===2?<Subscript size={14}/>:null}{["보통","위첨자","아래첨자"][i]}
            </button>)}
        </div>
        <label className="flex items-center gap-2 text-xs font-semibold">
          <input type="checkbox" data-command="xlsx.942" checked={!!patch.auto} className="accent-emerald-700"
            onChange={e=>change({auto:e.target.checked})}/>글꼴 색 자동
        </label>
        <div className="space-y-2 border-t border-slate-200 pt-3">
          <div className="flex justify-between text-xs font-semibold">
            <span>채우기 테마색</span><span className="text-slate-600">{names[color]??"변경 안 함"}</span>
          </div>
          <div className="grid grid-cols-10 gap-1.5" role="group" aria-label="채우기 테마색" data-command="xlsx.948">
            {theme.colors.map((rgb,i)=><button type="button" key={i} disabled={!rgb} aria-label={names[i]} title={names[i]}
              aria-pressed={patch.fill===i} style={{backgroundColor:rgb}}
              className="flex h-7 items-center justify-center rounded border border-slate-300 aria-pressed:ring-2 aria-pressed:ring-emerald-700 aria-pressed:ring-offset-1 disabled:opacity-30"
              onClick={()=>change(patch.fill===i?{fill:undefined,tint:undefined}:{fill:i,tint:patch.tint??0})}>
              {patch.fill===i&&<Check size={15} className="rounded-full bg-white text-emerald-900"/>}
            </button>)}
          </div>
          <label className="flex items-center gap-3 text-xs font-semibold">
            색조
            <input type="range" min="-100" max="100" step="1" data-command="xlsx.949" aria-label="색조"
              value={Math.round(tint*100)} disabled={!theme.colors[color]} className="min-w-0 flex-1 accent-emerald-700"
              onChange={e=>change({fill:color,tint:Number(e.target.value)/100})}/>
            <span className="w-10 text-right tabular-nums">{Math.round(tint*100)}%</span>
          </label>
        </div>
        <label className="flex items-center gap-2 border-t border-slate-200 pt-3 text-xs font-semibold">
          <input type="checkbox" data-command="xlsx.950" checked={!!patch.merge} disabled={!info.duplicates} className="accent-emerald-700"
            onChange={e=>change({merge:e.target.checked})}/>통합 문서 중복 스타일 합치기 · {info.duplicates}개
        </label>
        <p className="text-xs leading-5 text-slate-600">적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다. 일부 효과는 Excel에서 확인하세요.</p>
        {error&&<p role="alert" className="text-sm text-red-700">{error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="mr-auto text-xs text-slate-600" disabled={working} onClick={()=>{update({});fail("");}}>선택 초기화</button>
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!changed||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
