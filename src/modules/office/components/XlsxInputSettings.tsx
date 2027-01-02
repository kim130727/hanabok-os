import { useRef, useState } from "react";
import { useModalFocus } from "./useOfficeFocus";
import { defaultSeparators, type Separators } from "../adapters/office/xlsxCellInput.js";

const selectStyle = "w-full mt-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-blue-600";
const buttonStyle = "rounded-md px-3 py-2 text-sm font-semibold focus-visible:outline-2 focus-visible:outline-blue-600";

export function XlsxInputSettings({current, date1904, busy, apply, close}: {
  current: Separators; date1904: boolean; busy: boolean; apply: (next: Separators, use1904: boolean) => void; close: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [draft, setDraft] = useState(current);
  const [use1904, setUse1904] = useState(date1904);
  const {decimal, group} = draft;
  const conflict = decimal === group;
  return <dialog ref={dialog} aria-labelledby="xlsx-input-title" onCancel={e => {e.preventDefault(); if (!busy) close();}}
    onKeyDown={e => {e.stopPropagation(); if ((e.ctrlKey || e.metaKey) && e.key === "s") e.preventDefault();}}
    className="m-auto w-[min(440px,94vw)] max-h-[90vh] rounded-xl p-0 bg-white text-slate-800 shadow-2xl backdrop:bg-slate-950/40">
    <form onSubmit={e => {e.preventDefault(); if (!conflict && !busy) apply(draft,use1904);}}>
      <header className="border-b border-slate-200 px-5 py-4">
        <h2 id="xlsx-input-title" className="text-lg font-bold">환경 · 숫자 입력</h2>
        <p className="mt-1 text-xs leading-5 text-slate-600">구분자는 이 문서를 닫을 때까지 새로 입력하는 숫자에 적용됩니다.</p>
      </header>
      <div className="p-5">
        <div className="grid grid-cols-2 gap-3 text-sm font-semibold">
          <label>소수 구분자
            <select data-initial-focus data-command="xlsx.805" className={selectStyle} value={decimal}
              onChange={e => setDraft({...draft,decimal:e.target.value as Separators["decimal"]})}>
              <option value=".">마침표 (.)</option><option value=",">쉼표 (,)</option>
            </select>
          </label>
          <label>천 단위 구분자
            <select data-command="xlsx.806" className={selectStyle} value={group}
              onChange={e => setDraft({...draft,group:e.target.value as Separators["group"]})}>
              <option value=",">쉼표 (,)</option><option value=".">마침표 (.)</option>
              <option value=" ">공백</option><option value="">없음</option>
            </select>
          </label>
        </div>
        <div role="status" className="mt-4 flex flex-wrap items-center justify-between gap-2 rounded-lg bg-slate-50 px-3 py-3 text-sm">
          {conflict ? <span className="text-red-700">두 구분자를 다르게 선택하세요.</span> :
            <><span>입력 예시</span><strong className="text-lg tabular-nums text-[#1b3c73]">1{group}234{decimal}56</strong></>}
        </div>
        <fieldset className="mt-5 text-sm" disabled={busy}>
          <legend className="font-semibold">통합 문서 날짜 체계</legend>
          <div className="mt-2 grid grid-cols-2 gap-3">
            {[false,true].map(flag => <label key={String(flag)}
              className={"flex cursor-pointer items-center gap-2 rounded-md border px-3 py-2 "+
                (flag===use1904 ? "border-blue-600 bg-blue-50 text-blue-900" : "border-slate-300")}>
              <input type="radio" name="date-system" data-command={flag?"xlsx.812":"xlsx.811"}
                checked={flag===use1904} onChange={() => setUse1904(flag)}/>
              {flag?"1904년":"1900년"}
            </label>)}
          </div>
          <p role="status" className="mt-2 text-xs leading-5 text-slate-600">일련번호 1은 {use1904?"1904년 1월 2일":"1900년 1월 1일"}입니다.</p>
          {use1904!==date1904 && <p role="alert" className="mt-2 rounded-md bg-amber-50 p-2 text-xs leading-5 text-amber-950">
            기존 숫자는 유지되며 날짜 표시와 계산 결과가 바뀝니다. 적용하면 편집기를 다시 열어 실행 취소 기록이 초기화됩니다. 저장하면 파일에 반영됩니다.
          </p>}
        </fieldset>
      </div>
      <footer className="flex items-center gap-2 border-t border-slate-200 px-4 py-3">
        <button type="button" className={buttonStyle+" mr-auto text-slate-600 hover:bg-slate-100"} disabled={busy} onClick={() => setDraft(defaultSeparators)}>구분자 초기화</button>
        <button type="button" className={buttonStyle+" hover:bg-slate-100"} disabled={busy} onClick={close}>취소</button>
        <button type="submit" disabled={conflict || busy} className={buttonStyle+" bg-[#1b3c73] text-white hover:bg-blue-800 disabled:opacity-40"}>적용</button>
      </footer>
    </form>
  </dialog>;
}
