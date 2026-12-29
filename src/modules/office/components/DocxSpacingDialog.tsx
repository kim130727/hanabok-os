import {useEffect,useRef,useState} from "react";
import {ArrowUpDown,X} from "lucide-react";
import {alignLabels,emptySpacing,encodeSpacing,lineRules,spacingTargets,type SpacingDraft} from "../adapters/office/docxSpacing";
import type {SpacingSource} from "../adapters/office/docxSpacingXml";

const flags=[
  ["contextual","같은 스타일 간격 억제","docx.341"],
  ["grid","문단 격자 맞춤","docx.347"],
  ["before","자동 문단 앞 간격","docx.342"],
  ["after","자동 문단 뒤 간격","docx.343"],
] as const;
const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const secondary="rounded border border-slate-300 bg-white px-3 py-2 hover:bg-slate-50";
const toggled=(value:string)=>value==="1"?"켬":value==="0"?"끔":"상속";

export function DocxSpacingDialog({source,close,save}:{
  source:SpacingSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const {rows,initial}=source;
  const [from,start]=useState(initial);
  const [to,end]=useState(initial);
  const [draft,edit]=useState(emptySpacing);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const row=rows[from];
  const count=spacingTargets(rows,from,to,draft).length;
  const direct=rows.slice(from,to+1).filter(r=>r.direct).length;
  const line=lineRules.find(l=>l.id===draft.rule);
  const multiple=draft.rule==="auto";
  const rule=lineRules.find(l=>l.id===row.rule);
  const currentLine=rule?rule.label+" "+row.height+(row.rule==="auto"?"배":"pt"):"상속";
  let invalid="";
  try { encodeSpacing(draft); } catch (err) {invalid=(err as Error).message;}
  function update(patch:Partial<SpacingDraft>) {
    edit({...draft,...patch});
    fail("");
  }
  const option=(p:typeof row,i:number)=><option key={p.index} value={i}>{p.index+1} · {p.text.slice(0,36)}</option>;
  return <dialog ref={dialog} aria-label="문단 간격 세부 설정" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[34rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!count || invalid) return;
      try {save(source.createCopy(from,to,draft));} catch(err){fail(err instanceof Error?err.message:"사본을 저장하지 못했습니다.");}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <ArrowUpDown size={18}/><h2 className="flex-1 text-base font-semibold">문단 간격 세부 설정</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-2 gap-3">
          <label className="min-w-0">시작 문단
            <select className={field} aria-label="시작 문단" value={from}
              onChange={e=>{start(Number(e.target.value));end(Number(e.target.value));fail("");}}>
              {rows.map(option)}
            </select>
          </label>
          <label className="min-w-0">끝 문단
            <select className={field} aria-label="끝 문단" value={to} onChange={e=>{end(Number(e.target.value));fail("");}}>
              {rows.map((p,i)=>i>=from && p.block===row.block?option(p,i):null)}
            </select>
          </label>
        </div>
        <div className="space-y-1 rounded-lg border border-blue-100 bg-blue-50 p-3 text-xs text-blue-950" aria-live="polite">
          <p className="truncate font-semibold">시작 문단의 현재 설정 · {row.style||"기본 스타일"}</p>
          <p>줄 높이 {currentLine} · 정렬 {alignLabels[row.align]||row.align||"상속"}</p>
          <p>들여쓰기 왼쪽 {row.left||"상속"} · 오른쪽 {row.right||"상속"}</p>
        </div>
        <div className="grid grid-cols-2 gap-3">
          {flags.map(([key,label,command])=><label key={key}>{label}
            <select className={field} aria-label={label} value={draft[key]} data-command={command}
              onChange={e=>update({[key]:e.target.value})}>
              <option value="">유지 · {from===to?toggled(row[key]):"각 문단"}</option>
              <option value="1">켬</option><option value="0">끔</option><option value="inherit">스타일 상속</option>
            </select>
          </label>)}
        </div>
        <div className="space-y-2 border-t border-slate-200 pt-3">
          <div className="grid grid-cols-2 gap-3">
            <label>줄 높이 방식
              <select className={field} aria-label="줄 높이 방식" value={draft.rule} onChange={e=>{
                const rule=e.target.value;
                update({rule,height:rule===row.rule?row.height:rule==="auto"?"1.5":"16",except:false});
              }}>
                <option value="">유지</option>
                {lineRules.map(r=><option key={r.id} value={r.id} data-command={r.command}>{r.label}</option>)}
                <option value="inherit">스타일 상속</option>
              </select>
            </label>
            <label>줄 높이 ({multiple?"배":"pt"})
              <input className={field+" disabled:bg-slate-50"} aria-label="줄 높이" data-command={line?.command}
                type="number" disabled={!line} value={line?draft.height:""} min={multiple?0.5:0.05} max={multiple?10:1584}
                step={multiple?"any":0.05} onChange={e=>update({height:e.target.value})}/>
            </label>
          </div>
          <label className="flex items-center gap-2 text-sm">
            <input type="checkbox" data-command="docx.348" aria-label="직접 지정한 줄 높이 유지" disabled={!line}
              checked={draft.except} onChange={e=>update({except:e.target.checked})}/>
            직접 지정한 줄 높이 유지 ({direct}개 문단)
          </label>
        </div>
        <div className="grid grid-cols-2 gap-3 border-t border-slate-200 pt-3">
          {(["left","right"] as const).map(side=><label key={side}>{side==="left"?"왼쪽":"오른쪽"} 들여쓰기 (pt)
            <input type="number" className={field} value={draft[side]} placeholder="유지" data-command="docx.349"
              min="-1584" max="1584" step="0.05" onChange={e=>update({[side]:e.target.value})}/>
          </label>)}
          <label>여백 내 정렬
            <select className={field} aria-label="여백 내 정렬" value={draft.align} data-command="docx.350"
              onChange={e=>update({align:e.target.value})}>
              <option value="">유지</option>
              {Object.entries(alignLabels).map(([value,label])=><option key={value} value={value}>{label}</option>)}
              <option value="inherit">스타일 상속</option>
            </select>
          </label>
          <button type="button" className={secondary+" self-end"} onClick={()=>update({left:"0",right:"0"})}>양쪽 들여쓰기 0pt</button>
        </div>
      </div>
      {(invalid||error) && <p className="px-5 pb-2 text-sm text-red-700" role="alert">{invalid||error}</p>}
      <footer className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-200 p-4">
        <span className="mr-auto text-sm text-slate-600" role="status">적용 대상 {count}개 문단</span>
        <button type="button" className={secondary} onClick={close}>취소</button>
        <button type="submit" disabled={!count||!!invalid} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">간격 적용 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
