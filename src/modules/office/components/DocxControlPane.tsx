import {useEffect,useRef,useState} from "react";
import {PanelRight,X} from "lucide-react";
import {lengthOf,type Draft} from "../adapters/office/docxControls";
import type {ControlSource} from "../adapters/office/docxControlsXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const btn="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm disabled:opacity-50";

export function DocxControlPane({source,close,save}:{
  source:ControlSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const {controls,fresh}=source;
  const [d,update]=useState(controls[0]?.draft??fresh);
  const [remove,confirm]=useState(false);
  const [error,fail]=useState("");
  const old=controls[d.target],locked=!!old?.draft.readOnly,repeat=d.kind==="repeat";
  const duplicate=source.duplicates(d);
  const resize=!locked&&(!old||old.resize);
  useEffect(()=>{
    const pane=ref.current!;
    pane.showModal();
    pane.querySelector("select")?.focus();
    return ()=>pane.close();
  },[]);
  function change(patch:Partial<Draft>) {fail("");update({...d,...patch});}
  function input(index:number,value:string) {
    change({values:d.values.map((v,i)=>i===index?value:v)});
  }
  let problem="";
  try {source.validate(d,remove);} catch(err) {problem=(err as Error).message;}
  function write() {
    try {save(source.save(d,remove));} catch(err) {fail((err as Error).message);}
  }
  return <dialog ref={ref} aria-label="콘텐츠 컨트롤" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="my-auto ml-auto mr-2 w-[29rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex max-h-[94dvh] flex-col text-sm text-slate-800">
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <PanelRight size={18}/><h2 className="flex-1 text-base font-semibold">콘텐츠 컨트롤</h2>
        <button aria-label="콘텐츠 컨트롤 닫기" onClick={close}><X size={18}/></button>
      </header>
      <section className="min-h-0 space-y-3 overflow-y-auto p-4">
        <label className="block">편집 대상
          <select aria-label="편집 대상" className={field} value={old?d.target:repeat?-2:-1}
            onChange={e=>{
              const target=Number(e.target.value);
              confirm(false);fail("");
              update(controls[target]?.draft??{...fresh,kind:target===-2?"repeat":"text"});
            }}>
            <option value="-1">새 텍스트 컨트롤</option>
            <option value="-2" data-command="docx.609">새 반복 섹션</option>
            {controls.map((c,i)=><option key={i} value={i}>{c.label}</option>)}
          </select>
        </label>
        {old?.issue?<div className="space-y-2 break-words" data-command="docx.610">
          <p className="rounded-md bg-amber-50 p-3 text-amber-900">{old.issue}</p>
          <p>태그 · {d.tag||"없음"}</p><p>기존 내용 · {old.sample||"비어 있음"}</p>
        </div>:<>
          {!old&&<label className="block">{repeat?"문단 뒤에 삽입":"문단 끝에 삽입"}
            <select aria-label="삽입 문단" className={field} value={d.at} onChange={e=>change({at:Number(e.target.value)})}>
              {source.paragraphs.map((p,i)=><option key={i} value={i}>{p}</option>)}
            </select>
          </label>}
          <div className="flex gap-3">
            <label className="min-w-0 flex-1">제목
              <input className={field} disabled={remove||locked} value={d.alias} onChange={e=>change({alias:e.target.value})}/>
            </label>
            <label className="min-w-0 flex-1">태그
              <input className={field} disabled={remove||locked} value={d.tag} onChange={e=>change({tag:e.target.value})}/>
            </label>
          </div>
          {!!duplicate&&<p role="status" data-command="docx.605" className="rounded-md bg-amber-50 p-2 text-amber-900">
            같은 태그를 쓰는 컨트롤이 {duplicate}개 더 있습니다. ID로 구분합니다.
          </p>}
          <fieldset disabled={remove||locked} className="min-w-0 space-y-3">
            {!repeat&&<label className="block">자리 표시자
              <input data-command="docx.601" className={field} value={d.placeholder} placeholder="비어 있을 때 표시할 문구"
                onChange={e=>change({placeholder:e.target.value})}/>
            </label>}
            <label className="block">기본값
              <input data-command="docx.602" className={field} value={d.initial} onChange={e=>change({initial:e.target.value})}/>
            </label>
            <div className="flex items-end gap-4">
              <label className="min-w-0 flex-1">글자 수 제한
                <input data-command="docx.604" className={field} inputMode="numeric" placeholder="제한 없음"
                  value={d.limit} onChange={e=>change({limit:e.target.value})}/>
              </label>
              <label className="flex items-center gap-2 pb-2">
                <input data-command="docx.603" type="checkbox" checked={d.required} onChange={e=>change({required:e.target.checked})}/>필수 입력
              </label>
            </div>
            <div className="space-y-2 rounded-md bg-slate-50 p-3">
              {d.values.map((v,i)=><div key={i}>
                <div className="flex items-center justify-between gap-2">
                  <span>{repeat?"항목 "+(i+1):"입력값"} · {lengthOf(v)}자</span>
                  <button className="text-blue-700 disabled:text-slate-400" disabled={!d.initial} onClick={()=>input(i,d.initial)}>기본값 적용</button>
                </div>
                <input className={field} aria-label={repeat?"항목 "+(i+1):"입력값"} value={v} placeholder={d.placeholder}
                  onChange={e=>input(i,e.target.value)}/>
              </div>)}
              {repeat&&<div className="flex flex-wrap gap-2" data-command="docx.609">
                <button className={btn} disabled={!resize} onClick={()=>change({values:[...d.values,d.initial]})}>항목 추가</button>
                <button className={btn} disabled={!resize||d.values.length<=1||!!old&&!old.draft.allowDelete&&d.values.length<=old.draft.values.length}
                  onClick={()=>change({values:d.values.slice(0,-1)})}>마지막 항목 삭제</button>
              </div>}
            </div>
          </fieldset>
          <div className="flex flex-wrap gap-4 border-t border-slate-200 pt-3">
            <label className="flex items-center gap-2">
              <input data-command="docx.606" type="checkbox" disabled={remove} checked={d.readOnly}
                onChange={e=>change({readOnly:e.target.checked})}/>읽기 전용
            </label>
            <label className="flex items-center gap-2">
              <input data-command="docx.608" type="checkbox" disabled={remove} checked={d.allowDelete}
                onChange={e=>change({allowDelete:e.target.checked})}/>컨트롤 삭제 허용
            </label>
          </div>
          {locked&&<p className="text-xs text-slate-600">잠금을 해제한 사본을 다시 열어 입력할 수 있습니다.</p>}
          {!d.readOnly&&!d.allowDelete&&<p className="text-xs text-blue-800" data-command="docx.607">컨트롤 내부만 편집할 수 있습니다.</p>}
          {old&&!repeat&&old.draft.allowDelete&&<label className="flex items-center gap-2">
            <input type="checkbox" checked={remove} onChange={e=>{fail("");confirm(e.target.checked);}}/>
            기존 내용을 남기고 컨트롤만 제거
          </label>}
        </>}
      </section>
      {!old?.issue&&(error||problem)&&<p role="alert" className="px-4 py-2 text-red-700">{error||problem}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        <button className={btn} onClick={close}>닫기</button>
        <button className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40" disabled={!!problem} onClick={write}>
          {remove?"제거한 사본 저장":"컨트롤 사본 저장"}
        </button>
      </footer>
    </div>
  </dialog>;
}
