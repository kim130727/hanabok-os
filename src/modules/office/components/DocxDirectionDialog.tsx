import { useEffect, useRef, useState } from "react";
import { directionSegments } from "../adapters/office/directionSegments";
import { directionCopy, type DirectionChoice, type DirectionDocument } from "../adapters/office/docxDirection";

export function DocxDirectionDialog({source,close,save}: {
  source: DirectionDocument;
  close: () => void;
  save: (bytes: Uint8Array) => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [id,select] = useState(0);
  const [run,setRun] = useState(0);
  const [changes,update] = useState(new Map<number,DirectionChoice>());
  const [error,setError] = useState("");
  const para = source.paragraphs[id];
  const choice = changes.get(id) ?? para;
  const vertical = choice.flow !== "lrTb";
  const change = (patch: Partial<DirectionChoice>) =>
    update(new Map(changes).set(id,{...choice,...patch}));
  useEffect(()=>{
    const el = dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const control = "block mt-1 w-full border border-slate-300 rounded px-2 py-1.5 bg-white";
  return <dialog ref={dialog} aria-label="글자 방향과 세로쓰기"
    className="m-auto w-[30rem] max-w-[94vw] max-h-[92vh] overflow-auto rounded-xl border border-slate-200 bg-white p-5 text-sm text-slate-800 shadow-xl backdrop:bg-slate-900/30"
    onCancel={close} onKeyDown={e=>e.stopPropagation()}>
    <h2 className="text-base font-semibold text-blue-950">글자 방향과 세로쓰기</h2>
    <p className="my-2 text-xs text-slate-600">단순 본문 문단을 선택하세요. 변경한 방향은 내려받는 사본에만 적용됩니다.</p>
    <label className="block">본문 문단
      <select className={control} value={id} onChange={e=>{select(+e.target.value); setRun(0);}}>
        {source.paragraphs.map((p,i)=><option key={p.index} value={i}>
          {p.index+1}. {p.list?"[목록] ":""}{p.text.join("").slice(0,55)}{changes.has(i)?" •":""}
        </option>)}
      </select>
    </label>
    <div className="my-3 grid grid-cols-2 gap-3">
      <label>문단 방향
        <select className={control} data-command="docx.271" value={choice.rtl?"rtl":"ltr"}
          onChange={e=>change({rtl:e.target.value==="rtl"})}>
          <option value="ltr">왼쪽 → 오른쪽</option><option value="rtl">오른쪽 → 왼쪽</option>
        </select>
      </label>
      <label>조판 방식
        <select className={control} data-command="docx.275" value={choice.flow} onChange={e=>change({flow:e.target.value})}>
          <option value="lrTb">가로쓰기</option><option value="tbRl" data-command="docx.276">세로 · 라틴 회전</option>
          <option value="tbRlV">세로 · 모두 세움</option>
        </select>
      </label>
      <label className="min-w-0">글자 구간
        <select className={control} value={run} onChange={e=>setRun(+e.target.value)}>
          {para.text.map((t,i)=><option key={i} value={i}>{i+1}. {t.slice(0,40)}</option>)}
        </select>
      </label>
      <label>구간 방향
        <select className={control} data-command="docx.272" value={choice.directions[run]}
          onChange={e=>change({directions:choice.directions.map((d,i)=>i===run?e.target.value as typeof d:d)})}>
          <option value="auto">기본값</option><option value="rtl">오른쪽 → 왼쪽</option><option value="ltr">왼쪽 → 오른쪽</option>
        </select>
      </label>
    </div>
    <div className="text-xs text-slate-600">방향 미리보기 · 문자를 선택해 순서를 확인하세요.</div>
    <div key={id} role="textbox" aria-label="방향 미리보기" aria-readonly="true" tabIndex={0}
      contentEditable suppressContentEditableWarning onBeforeInput={e=>e.preventDefault()}
      onPaste={e=>e.preventDefault()} onCut={e=>e.preventDefault()} onDrop={e=>e.preventDefault()}
      onKeyDown={e=>{if (!["ArrowLeft","ArrowRight","ArrowUp","ArrowDown","Home","End","Tab","Escape","Shift"].includes(e.key) &&
        !((e.ctrlKey||e.metaKey)&&["c","a"].includes(e.key))) e.preventDefault();}}
      className="mt-1 h-36 w-full overflow-auto rounded border border-slate-300 p-3 text-lg whitespace-pre-wrap select-text"
      dir={choice.rtl?"rtl":"ltr"} data-command="docx.278"
      style={{writingMode:vertical?"vertical-rl":"horizontal-tb",textOrientation:choice.flow==="tbRlV"?"upright":"mixed"}}>
      {para.list && <span data-command="docx.279" contentEditable={false}>• </span>}
      {para.text.map((t,i)=><span key={i} className={i===run?"bg-blue-50":""}
        dir={choice.directions[i]==="auto"?undefined:choice.directions[i]}>
          {directionSegments(t).map(({text,command,title},n)=><span key={n} title={title} data-command={command}>{text}</span>)}
        </span>)}
    </div>
    {error && <p role="alert">{error}</p>}
    <div className="mt-4 flex justify-end gap-2">
      <button type="button" className="rounded border px-3 py-2" onClick={close}>취소</button>
      <button type="button" data-command="docx.280" className="rounded bg-blue-800 px-3 py-2 text-white disabled:opacity-50"
        disabled={!changes.size} onClick={()=>{
          try { save(directionCopy(source,changes)); }
          catch { setError("방향을 적용하지 못했습니다."); }
        }}>방향 적용 사본 저장</button>
    </div>
  </dialog>;
}
