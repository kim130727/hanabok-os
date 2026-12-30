import {useEffect,useRef,useState} from "react";
import {FileText,X} from "lucide-react";
import {fields,kinds,type Kind} from "../adapters/office/docxInfoFields";
import type {Draft,InfoFieldSource} from "../adapters/office/docxInfoFieldXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm";

export function DocxInfoFieldDialog({source,kind,close,save}:{
  source:InfoFieldSource;kind:Kind;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [draft,update]=useState<Draft>({at:source.selected,existing:-1,
    code:{kind,property:source.properties[0].name,path:false}});
  const [error,fail]=useState("");
  function change(patch:Partial<Draft>) {fail("");update({...draft,...patch});}
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector("select")?.focus();
    return ()=>dialog.close();
  },[]);
  const current=source.existing[draft.existing],code=current?.code??draft.code;
  let result:ReturnType<InfoFieldSource["preview"]>|undefined,problem="";
  try {result=source.preview(draft);} catch(err) {problem=(err as Error).message;}
  return <dialog ref={ref} aria-label="문서 정보 필드" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[30rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!result) return;
      try {save(source.save(draft));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <FileText size={18}/><h2 className="flex-1 text-base font-semibold">문서 정보 필드</h2>
        <button type="button" aria-label="필드 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-4 py-3">
        {!!source.existing.length&&<label className="block">작업
          <select className={field} aria-label="필드 작업" value={draft.existing}
            onChange={e=>change({existing:Number(e.target.value)})}>
            <option value="-1">새 필드 삽입</option>
            <optgroup label="기존 결과 갱신">{source.existing.map((item,i)=>
              <option key={i} value={i}>{item.at+1}문단 · {item.instruction} · {item.previous.slice(0,28)}</option>)}</optgroup>
          </select>
        </label>}
        {!current&&<>
          <label className="block">필드 종류
            <select className={field} aria-label="필드 종류" value={code.kind}
              onChange={e=>change({code:{...code,kind:e.target.value as Kind,path:false}})}>
              {kinds.map(k=><option key={k} value={k} data-command={fields[k][1]}>{fields[k][0]} · {k}</option>)}
            </select>
          </label>
          {code.kind==="DOCPROPERTY"&&<label className="block">속성
            <select className={field} aria-label="문서 속성 선택" value={code.property}
              onChange={e=>change({code:{...code,property:e.target.value}})}>
              {source.properties.map((p,i)=><option key={i} value={p.name}>{p.label}</option>)}
            </select>
          </label>}
          {code.kind==="FILENAME"&&<label className="flex items-center gap-2">
            <input type="checkbox" checked={code.path} onChange={e=>change({code:{...code,path:e.target.checked}})}/>
            경로 포함
          </label>}
          <label className="block">삽입 문단 끝
            <select className={field} aria-label="삽입 문단 끝" value={draft.at}
              onChange={e=>change({at:Number(e.target.value)})}>
              {source.paragraphs.map((label,i)=><option key={i} value={i}>{label}</option>)}
            </select>
          </label>
        </>}
        {code.path&&<p className="rounded-md bg-amber-50 p-2 text-xs text-amber-900">
          사본에는 현재 파일 이름만 저장합니다. Word에서 필드를 갱신하면 폴더 경로가 노출될 수 있습니다.
        </p>}
        <div className="space-y-2 break-all rounded-lg bg-slate-50 p-3" aria-live="polite">
          {current&&<p className="max-h-20 overflow-y-auto text-xs text-slate-600">기존 결과 · {current.previous||"빈 값"}</p>}
          {result&&<>
            <p className="text-xs text-slate-600">필드 코드</p>
            <code className="block text-sm text-blue-900">{result.instruction}</code>
            <p className="border-t border-slate-200 pt-2 text-xs text-slate-600">저장할 결과</p>
            <p className="max-h-28 overflow-y-auto whitespace-pre-wrap font-semibold">{result.value||
              "기록된 값이 없어 빈 필드로 저장합니다."}</p>
          </>}
          {(problem||error)&&<p role="alert" className="text-red-700">{error||problem}</p>}
        </div>
        <p className="text-xs text-slate-600">현재 문서 기준입니다. 저장 후 속성이나 배치가 바뀌면 필드를 다시 갱신하세요.</p>
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!result} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">필드 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
