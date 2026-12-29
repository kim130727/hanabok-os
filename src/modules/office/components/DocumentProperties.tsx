import { useModalFocus } from "./useOfficeFocus";
import { useEffect, useRef, useState } from "react";
import type { Properties } from "../adapters/office/documentProperties";

export interface PropertiesPort {
  load: () => Promise<Properties>;
  apply: (model: Properties) => void;
}

const labels = ["제목", "주제", "작성자", "마지막 수정자", "생성 시각", "수정 시각", "설명", "키워드"];
const input = "w-full min-w-0 border border-slate-300 rounded-md px-2.5 py-2 bg-white text-sm text-slate-900 disabled:bg-slate-100 focus-visible:outline-2 focus-visible:outline-blue-600";
const button = "px-3 py-2 rounded-md text-sm font-medium hover:bg-slate-100 focus-visible:outline-2 focus-visible:outline-blue-600";

export function DocumentProperties({ port, canEdit, close }: { port: PropertiesPort; canEdit: boolean; close: () => void }) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [model, setModel] = useState<Properties>();
  const [error, setError] = useState("");
  const initial = useRef(port);
  useModalFocus(dialog);
  useEffect(() => {
    let stale = false;
    initial.current.load().then(value => {
      if (!stale) setModel(value);
    }).catch(e => { if (!stale) setError(e.message); });
    return () => { stale = true; };
  }, []);
  const ready = !!model;
  useEffect(() => { if (ready) dialog.current?.querySelector("input")?.focus(); }, [ready]);
  function apply() {
    if (!model || !canEdit) return;
    for (const i of [4, 5]) {
      const v = model.values[i];
      if (v && (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/.test(v) ||
        !Number.isFinite(Date.parse(v)) || new Date(v.slice(0, 10)).toISOString().slice(0, 10) !== v.slice(0, 10)))
        return setError(labels[i] + "을 확인하세요. 예시 2026-12-28T09:00:00+09:00");
    }
    const invalid = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;
    if ([...model.values, ...model.extras.flatMap(p => [p.name, p.value])].some(v => invalid.test(v)))
      return setError("속성에 사용할 수 없는 제어 문자가 있습니다.");
    const names = model.extras.map(p => p.name.trim().toLowerCase());
    if (names.includes("") || new Set(names).size !== names.length) return setError("속성 이름을 중복 없이 입력하세요.");
    port.apply({ ...model, extras: model.extras.map(p => p.pid ? p : { ...p, name: p.name.trim() }) });
    close();
  }
  return <dialog ref={dialog} aria-label="문서 정보" onCancel={close}
    onKeyDown={e => { e.stopPropagation(); if ((e.ctrlKey || e.metaKey) && e.key === "s") e.preventDefault(); }}
    className="m-auto w-[min(620px,94vw)] max-h-[90vh] p-0 rounded-xl shadow-2xl text-slate-800 bg-white select-text backdrop:bg-slate-950/40">
    <div className="flex flex-col max-h-[90vh]">
      <header className="px-5 py-4 border-b border-slate-200">
        <h2 className="text-lg font-bold">문서 정보</h2>
        <p className="text-xs text-slate-600 mt-1">{canEdit ? "적용한 속성은 문서 저장 시 파일에 반영됩니다." : "읽기 전용"}</p>
      </header>
      <div className="p-5 overflow-y-auto min-h-0" onChange={() => setError("")}>
        {!model && !error && <p role="status">속성을 읽고 있습니다.</p>}
        {model && <>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            {labels.map((label, i) => <label key={label} className="text-xs font-medium min-w-0 grid gap-1">
              {label}
              <input className={input} data-command-id={"core." + (121 + i)} readOnly={!canEdit}
                placeholder={i === 4 || i === 5 ? "YYYY-MM-DDThh:mm:ssZ" : ""}
                value={model.values[i]} onChange={e => setModel({ ...model, values: model.values.map((v,j) => i === j ? e.target.value : v) })}/>
            </label>)}
          </div>
          <div className="flex justify-between items-center mt-5 border-t border-slate-200 pt-3">
            <h3 className="text-sm font-bold">사용자 지정 속성</h3>
            {canEdit && <button className={button + " text-blue-700"} data-command-id="core.129"
              onClick={() => setModel({...model, extras: [...model.extras, {name:"", value:"", type:"lpwstr", pid:""}]})}>+ 속성 추가</button>}
          </div>
          {model.extras.length === 0 && <p className="text-xs text-slate-500 py-2">등록된 속성이 없습니다.</p>}
          {model.extras.map((p,i) => <div className="flex items-center gap-2 mt-2" key={i}>
            <input aria-label="속성 이름" placeholder="이름" className={input} value={p.name} readOnly={!canEdit || !!p.pid}
              onChange={e => setModel({...model, extras:model.extras.map((x,j)=>i===j?{...x,name:e.target.value}:x)})}/>
            <input aria-label="속성 값" placeholder="값" className={input} value={p.value} readOnly={!canEdit || p.type !== "lpwstr"}
              onChange={e => setModel({...model, extras:model.extras.map((x,j)=>i===j?{...x,value:e.target.value}:x)})}/>
            <span className="shrink-0 whitespace-nowrap text-xs text-slate-500">{p.type === "lpwstr" ? "텍스트" : p.type}</span>
            {canEdit && <button className={button + " shrink-0 text-red-700"} data-command-id="core.130"
              onClick={()=>setModel({...model,extras:model.extras.filter((_,j)=>i!==j)})}>삭제</button>}
          </div>)}
          {canEdit && <p className="text-xs text-slate-500 mt-3">기본 속성을 삭제하려면 해당 입력란을 비우세요.</p>}
        </>}
      </div>
      {error && <p role="alert" className="px-5 pb-2 text-sm text-red-700">{error}</p>}
      <footer className="flex justify-end gap-2 px-5 py-3 border-t border-slate-200">
        <button className={button} onClick={close}>{canEdit ? "취소" : "닫기"}</button>
        {canEdit && <button className="px-5 py-2 rounded-md text-sm font-semibold bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50" disabled={!model} onClick={apply}>적용</button>}
      </footer>
    </div>
  </dialog>;
}
