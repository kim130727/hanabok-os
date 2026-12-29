import { useModalFocus } from "./useOfficeFocus";
import { useEffect, useRef, useState } from "react";
import { delays, listDrafts, removeDraft, type RecoveryDraft } from "../adapters/office/recovery";

export interface RecoveryPort {
  scope: string;
  seconds: number;
  setSeconds: (seconds: number) => void;
  warning: string;
  eligible: (row: RecoveryDraft) => Promise<boolean>;
  restore: (row: RecoveryDraft) => Promise<void>;
  download: (row: RecoveryDraft) => void;
}

const button = "rounded-md border border-slate-300 px-3 py-2 font-medium disabled:opacity-50 hover:bg-slate-100";
export function DraftRecovery({port, close}: {port: RecoveryPort; close: () => void}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [rows, setRows] = useState<RecoveryDraft[]>([]);
  const [index, setIndex] = useState(0);
  const [action, setAction] = useState<"restore" | "discard" | null>(null);
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState("");
  const [allowed, setAllowed] = useState(false);
  const row = rows[index];

  useModalFocus(dialog);
  useEffect(() => {
    let active = true;
    listDrafts(port.scope).then(data => {
      if (active) setRows(data);
    }).catch(() => setError("이 기기의 초안을 읽을 수 없습니다.")).finally(() => setBusy(false));
    return () => { active = false; };
  }, [port.scope]);

  useEffect(() => {
    let active = true;
    setAllowed(false);
    if (row) void port.eligible(row).then(ok => { if (active) setAllowed(ok); });
    return () => { active = false; };
  }, [row, port]);

  async function confirm() {
    setBusy(true);
    setError("");
    try {
      if (action === "restore") {
        await port.restore(row);
        close();
      } else {
        await removeDraft(port.scope, row);
        setRows(await listDrafts(port.scope));
        setIndex(0);
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : "초안을 처리할 수 없습니다.");
    } finally {
      setAction(null);
      setBusy(false);
    }
  }

  return <dialog ref={dialog} aria-label="초안 복구" onCancel={e => busy ? e.preventDefault() : close()}
    onKeyDown={e => { e.stopPropagation(); if ((e.ctrlKey || e.metaKey) && e.key === "s") e.preventDefault(); }}
    className="m-auto w-[min(560px,94vw)] max-h-[90vh] p-5 rounded-xl shadow-2xl text-sm text-slate-800 bg-white backdrop:bg-slate-950/40">
    <header className="flex items-center justify-between mb-4">
      <h2 className="text-lg font-bold">초안 복구</h2>
      <button className={button} disabled={busy} onClick={close}>닫기</button>
    </header>
    <label className="flex items-center justify-between gap-2">오프라인 자동 저장 간격
      <select className={button} data-command-id="core.143" value={port.seconds}
        onChange={e => port.setSeconds(Number(e.target.value))}>
        {delays.map(n => <option key={n} value={n}>{n}초</option>)}
      </select>
    </label>
    <p className="mt-2 mb-4 text-slate-600" data-command-id="core.141">자동 저장을 켜면 이 기기에 초안당 최대 10 MiB까지 보관합니다.</p>
    {port.warning && <p role="alert" data-command-id="core.142">{port.warning}</p>}
    {row ? <section className="border-t border-slate-200 pt-4">
      <label className="font-semibold">미동기화 초안 ({rows.length})
        <select className="block w-full mt-2 p-2 border border-slate-300 rounded-md" data-command-id="core.145"
          disabled={busy || !!action} value={index} onChange={e => { setIndex(Number(e.target.value)); setError(""); }}>
          {rows.map((r,i) => <option key={r.key} value={i}>{r.title} · v{r.version} · {new Date(r.savedAt).toLocaleString("ko-KR")}</option>)}
        </select>
      </label>
      <p className="my-3 text-slate-600" data-command-id="core.144">문서 #{row.id} · {row.doc_type} · <span data-command-id="core.146">원본 v{row.version}</span> · {Math.ceil(row.bytes.length / 1024)} KiB</p>
      {!allowed && <p role="status" data-command-id="core.149">원본이 다르거나 현재 편집 중입니다. 초안을 내려받아 확인하세요.</p>}
      {action ? <>
        <p role="alert" className="my-3">{action === "restore" ? "초안으로 현재 문서를 교체하고 저장할까요?" : "이 기기에서 초안을 삭제할까요? 삭제 후에는 복구할 수 없습니다."}</p>
        <div className="flex flex-wrap justify-end gap-2">
          <button className={button} disabled={busy} onClick={() => setAction(null)}>취소</button>
          <button className={button + " text-red-700"} disabled={busy || (action === "restore" && !allowed)} onClick={confirm}>
            {action === "restore" ? "저장 확인" : "삭제 확인"}
          </button>
        </div>
      </> : <div className="mt-4 flex flex-wrap justify-end gap-2">
        <button className={button} data-command-id="core.148" onClick={() => setAction("discard")}>무시</button>
        <button className={button} data-command-id="core.150" onClick={() => port.download(row)}>초안 다운로드</button>
        <button className="px-3 py-2 rounded-md bg-blue-700 text-white disabled:opacity-50" data-command-id="core.147"
          disabled={!allowed} onClick={() => setAction("restore")}>복구 후 저장</button>
      </div>}
    </section> : !busy && !error && <p role="status">미동기화 초안이 없습니다.</p>}
    {error && <p className="mt-3 text-red-700" role="alert">{error}</p>}
  </dialog>;
}
