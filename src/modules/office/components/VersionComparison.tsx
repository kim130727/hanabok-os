import { editLabels, retryOfficeRead } from "../adapters/office/concurrentEdits";
import { useModalFocus } from "./useOfficeFocus";
import { useEffect, useRef, useState } from "react";
import type { OfficeDocumentItem } from "../types/office";
import { conflictReason, type ConflictEvent } from "../adapters/office/versionConflict";

export type Snapshot = {doc:OfficeDocumentItem; bytes:Uint8Array; reason?:ConflictEvent["reason"]; editDetail?:ConflictEvent["editDetail"]};
export interface VersionPort {
  compare(): void;
  close(): void;
  events: ConflictEvent[];
  snapshot?: Snapshot;
  read(): Promise<{buffer:ArrayBuffer; etag:string; title?:string}>;
  copy?: (bytes:Uint8Array) => Promise<number>;
  download(bytes:Uint8Array): void;
}

async function preview(bytes: Uint8Array, doc: OfficeDocumentItem) {
  if (!bytes.length) return "빈 문서";
  const { inspectOoxmlPackage } = await import("../adapters/office/ooxmlPackage.js");
  const format = doc.doc_type.toLowerCase() as "xlsx" | "docx" | "pptx";
  const pkg = inspectOoxmlPackage(bytes, format);
  if (pkg.errors.length) return "미리보기를 만들 수 없습니다.";
  const parts = format === "docx" ? ["word/document.xml"] : format === "pptx" ?
    ["ppt/slides/slide1.xml"] : ["xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"];
  for (const name of parts) {
    const part = pkg.readPartText(name);
    if (!part || part.length > 4000000) continue;
    const xml = new DOMParser().parseFromString(part, "application/xml");
    const texts = xml.getElementsByTagNameNS("*", "t");
    const nodes = texts.length ? texts : xml.getElementsByTagNameNS("*", "v");
    const sample = Array.from(nodes).slice(0, 30).map(el => el.textContent).join(" ").trim();
    if (sample) return sample.slice(0, 220);
  }
  return "표시할 텍스트가 없습니다.";
}

const labels = {changed:"원본 버전 변경", deleted:"원본 삭제 또는 찾을 수 없음", renamed:"이름 변경"};
const button = "rounded-md border border-slate-300 px-3 py-2 hover:bg-slate-100 disabled:opacity-50 focus-visible:outline-blue-700";

export function VersionComparison({port, snapshot}: {port:VersionPort; snapshot:Snapshot}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [mine, setMine] = useState("불러오는 중…");
  const [remote, setRemote] = useState("");
  const [tag, setTag] = useState("");
  const [refresh, setRefresh] = useState(0);
  const [busy, setBusy] = useState(false);
  const [copyId, setCopyId] = useState<number>();
  const [error, setError] = useState("");
  const {doc, bytes, reason} = snapshot;
  useModalFocus(dialog);
  useEffect(() => {
    let active = true;
    preview(bytes, doc).then(text => { if (active) setMine(text); })
      .catch(() => { if (active) setMine("미리보기 실패"); });
    return () => { active = false; };
  }, [snapshot]);
  useEffect(() => {
    let active = true;
    setRemote("조회 중…");
    setTag("");
    const controller = new AbortController();
    retryOfficeRead(() => port.read(), controller.signal).then(async result => {
      const text = await preview(new Uint8Array(result.buffer), doc);
      if (!active) return;
      setRemote(text);
      setTag([result.title || doc.title, result.etag && "ETag " + result.etag].filter(Boolean).join(" · "));
    }).catch(e => {
      if (active) setRemote(conflictReason(e) === "deleted" ? labels.deleted : "저장소 원본을 확인할 수 없습니다.");
    });
    return () => { active = false; controller.abort(); };
  }, [snapshot, refresh]);

  async function copy() {
    if (!port.copy || busy) return;
    setBusy(true);
    setError("");
    try { setCopyId(await port.copy(bytes)); }
    catch { setError("사본 저장을 확인하지 못했습니다. 문서 목록을 확인하세요."); }
    finally { setBusy(false); }
  }

  return <dialog ref={dialog} aria-label="버전 비교" onCancel={e => busy ? e.preventDefault() : port.close()}
    onKeyDown={e => { e.stopPropagation(); if ((e.ctrlKey || e.metaKey) && e.key === "s") e.preventDefault(); }}
    className="m-auto w-[min(680px,94vw)] max-h-[90vh] p-5 rounded-xl shadow-2xl text-sm text-slate-800 bg-white select-text backdrop:bg-slate-950/40">
    <header className="flex items-center justify-between gap-3 mb-3">
      <h2 className="text-lg font-bold">버전 비교</h2>
      <button className={button} disabled={busy} onClick={port.close}>닫기</button>
    </header>
    {reason && <p role="alert" className="rounded-md bg-amber-50 text-amber-900 p-3 mb-3">
      {labels[reason]} · 저장을 중단했습니다. {snapshot.editDetail && editLabels[snapshot.editDetail]} 현재 편집본을 사본으로 보관하세요.
    </p>}
    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 break-all">
      <section data-command-id="core.156" className="p-3 bg-blue-50 rounded-md">
        <h3 className="font-bold text-blue-800">내 편집본</h3>
        <p className="my-2 text-slate-600">{doc.title} · 기준 v{doc.version} · ETag {doc.remote_etag}</p>
        <p className="max-h-28 overflow-auto">{mine}</p>
      </section>
      <section data-command-id="core.157" className="p-3 bg-slate-100 rounded-md" aria-live="polite">
        <h3 className="font-bold">저장소 원본</h3>
        <p className="my-2 text-slate-600">{tag}</p>
        <p className="max-h-28 overflow-auto">{remote}</p>
      </section>
    </div>
    <p className="mt-3 text-slate-600">문서의 텍스트 일부만 표시합니다. 사본은 원본과 별도로 저장됩니다.</p>
    {port.events.length > 0 && <details className="mt-3" data-command-id="core.160">
      <summary className="cursor-pointer">현재 세션의 최근 충돌 ({port.events.length})</summary>
      {port.events.map((event,i) => <p key={i}>{new Date(event.at).toLocaleTimeString("ko-KR")} · v{event.version} · {labels[event.reason]}</p>)}
    </details>}
    {copyId !== undefined && <p role="status" className="mt-3 text-blue-800">사본 저장 완료 · 문서 #{copyId}</p>}
    {error && <p role="alert">{error}</p>}
    <footer className="flex flex-wrap justify-end gap-2 mt-4">
      <button className={button} data-command-id="core.159" onClick={() => setRefresh(n => n+1)}>원본 재조회</button>
      <button className={button} onClick={() => port.download(bytes)}>사본 다운로드</button>
      {port.copy && <button className="px-3 py-2 rounded-md bg-blue-700 text-white disabled:opacity-50"
        data-command-id="core.158" disabled={busy || copyId !== undefined} onClick={copy}>새 문서로 저장</button>}
    </footer>
  </dialog>;
}
