import {useEffect,useRef,useState} from "react";
import {Table2,X} from "lucide-react";
import {actions,commands,delimiters,initialRange,selecting,type Action,type Range,type Request,type Separator} from "../adapters/office/docxStructure";
import type {structureSource} from "../adapters/office/docxStructureXml";

const field="mt-1 block w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const pair="grid grid-cols-2 gap-3";
const inputNames={top:"시작 행",bottom:"끝 행",left:"시작 열",right:"끝 열"};
export function DocxStructureDialog({source,action,close,save}:{
  source:ReturnType<typeof structureSource>;action:Action;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const output=useRef<HTMLTextAreaElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  function range(i:number) {
    const s=source.selected?.table===i?source.selected:undefined;
    const t=source.tables[i];
    return t&&!t.problem?initialRange(t,s?.row??0,s?.cell??0):{top:0,bottom:0,left:0,right:0};
  }
  const [index,choose]=useState(source.selected?.table??-1);
  const [d,change]=useState<Request>(()=>({...range(index),action,separator:"tab",start:source.start,end:source.start}));
  const [error,fail]=useState("");
  const t=source.tables[index],a=d.action,from=a==="from",pick=selecting(a);
  function update(patch:Partial<Request>) {
    change({...d,...patch});fail("");
  }
  let preview:ReturnType<typeof source.inspect>|undefined,invalid="";
  try {preview=source.inspect(index,d);} catch(err) {invalid=(err as Error).message;}
  function position(k:keyof Range) {
    const row=k==="top"||k==="bottom";
    const title=a==="split"?"새 표 시작 행":inputNames[k];
    return <label className="min-w-0">{title}
      <select aria-label={title} className={field} value={d[k]} onChange={e=>{
        const n=Number(e.target.value);
        if (k==="top"&&n>d.bottom) update({top:n,bottom:n});
        else if (k==="left"&&n>d.right) update({left:n,right:n});
        else update({[k]:n});
      }}>
        {(row?t.rows:t.grid).map((_,i)=><option key={i} value={i}>
          {i+1}{row?" · "+t.rows[i].cells[0].text:"열"}
        </option>)}
      </select>
    </label>;
  }
  return <dialog ref={dialog} aria-label="표 구조 편집" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[35rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!preview) return;
      if (pick) {output.current?.focus();output.current?.select();return;}
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <Table2 size={18}/><h2 className="flex-1 text-base font-semibold">표 구조 편집</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-4">
        <div className={pair}>
          <label className="min-w-0">작업
            <select aria-label="작업" className={field} value={a} onChange={e=>update({action:e.target.value as Action})}>
              {commands.map((k,i)=><option key={k} value={k} data-command={"docx."+(441+i)}
                disabled={k!=="from"&&!source.tables.length}>{actions[k]}</option>)}
            </select>
          </label>
          {from?<label>구분자
            <select className={field} aria-label="구분자" value={d.separator} onChange={e=>update({separator:e.target.value as Separator})}>
              {Object.entries(delimiters).map(([k,v])=><option key={k} value={k}>{v}</option>)}
            </select>
          </label>:<label className="min-w-0">본문 표
            <select aria-label="본문 표" className={field} value={index} onChange={e=>{
              const i=Number(e.target.value);
              choose(i);update(range(i));
            }}>
              <option disabled value={-1}>표 선택</option>
              {source.tables.map((item,i)=><option key={i} value={i}>{i+1}. {item.title}</option>)}
            </select>
          </label>}
        </div>
        {from?<div className={pair}>
          {(["start","end"] as const).map(k=>{
            const title=k==="start"?"시작 문단":"끝 문단";
            return <label key={k} className="min-w-0">{title}
              <select className={field} aria-label={title} value={d[k]} onChange={e=>{
                const i=Number(e.target.value);
                update(k==="start"?{start:i,end:i}:{end:i});
              }}>
                {source.lines.map((line,i)=><option key={line.i} value={line.i}>{i+1}. {line.label}</option>)}
              </select>
            </label>;
          })}
        </div>:t&&!t.problem&&<>
          <div className="grid grid-cols-4 gap-1 rounded-lg bg-slate-100 p-1">
            {(["range","row","column","all"] as const).map((k,i)=>
              <button key={k} type="button" data-command={"docx."+(443+i)} aria-pressed={a===k}
                className={"rounded-md px-1 py-2 text-xs "+(a===k?"bg-blue-700 font-semibold text-white":"text-slate-700")}
                onClick={()=>update({action:k})}>{["셀 영역","행 전체","열 전체","표 전체"][i]}</button>)}
          </div>
          {["range","row","rows","split"].includes(a)&&<div className={pair}>
            {position("top")}{a!=="split"&&position("bottom")}
          </div>}
          {["range","column","cols"].includes(a)&&<div className={pair}>
            {position("left")}{position("right")}
          </div>}
          {(pick||a==="to")&&<div className="flex items-center gap-2 text-xs">
            <span>구분자</span>
            {Object.entries(delimiters).map(([k,v])=><button type="button" key={k} aria-pressed={d.separator===k}
              className={"rounded border px-3 py-1.5 "+(d.separator===k?"border-blue-600 bg-blue-50 text-blue-900":"border-slate-200")}
              onClick={()=>update({separator:k as Separator})}>{v}</button>)}
          </div>}
        </>}
        {preview&&<>
          <div className="space-y-2 rounded-lg bg-blue-50 p-3">
            <strong className="text-sm text-blue-950" aria-live="polite">{preview.description}</strong>
            <textarea ref={output} aria-label="대상 내용" readOnly value={preview.text} rows={5} wrap="off"
              className="block w-full resize-y rounded border border-blue-100 bg-white p-2 text-sm leading-relaxed"/>
          </div>
          <p className="text-xs leading-relaxed text-slate-600">{pick?
            "내용 선택을 누른 뒤 Ctrl+C로 복사하거나 작업에서 복제할 행이나 열을 정하세요.":
            a==="to"?"셀의 글자 서식은 유지됩니다. 표와 셀의 모양은 텍스트로 변환되지 않습니다.":
            "선택한 작업을 사본에 적용합니다. 원본은 유지됩니다."}</p>
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!preview} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">
          {pick?"내용 선택":"구조 사본 저장"}
        </button>
      </footer>
    </form>
  </dialog>;
}
