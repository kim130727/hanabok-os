import { readEditDetail } from "../adapters/office/concurrentEdits";
import { editorShortcut } from "../adapters/office/commandRouting";
import { downloadName } from "../adapters/office/inputSafety.js";
import { checkOriginal, conflictReason, saveSeparate, type ConflictEvent } from "../adapters/office/versionConflict";
import { fileSha256 } from "../adapters/office/saveIntegrity";
import { matchesDraft, stageDraft, removeDraft, type RecoveryDraft } from "../adapters/office/recovery";
import type { Properties } from "../adapters/office/documentProperties";
import { useContext, useMemo, useCallback, useEffect, useRef, useState } from "react";
import { OfficeCacheScope, useOfficeStorage } from "../adapters/office/storage";
import {
  encodeBytesToBase64,
  createWorkspaceMeta,
} from "../adapters/office/localWorkspaceMeta";
import type { OfficeDocumentItem } from "../types/office";

type Binary = ArrayBuffer | Uint8Array;

export interface UseOfficeFileShortcuts {
  onPrint?: () => void;
  onFind?: () => void;
  onReplace?: () => void;
  /** 자동 저장 디바운스 지연 시간(ms, 기본 8000ms) */
  autoSaveDelayMs?: number;
  composing?: boolean;
  prepareEdit?: (data: Uint8Array) => Uint8Array | Promise<Uint8Array>;
}

export {download as downloadOfficeFile};
function download(data: Binary, title: string, extension: string) {
  const link = document.createElement("a");
  const url = URL.createObjectURL(new Blob([new Uint8Array(data)]));
  link.download = downloadName(title, extension);
  link.href = url;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

export function useOfficeFile(
  doc: OfficeDocumentItem,
  format: "DOCX" | "XLSX" | "PPTX",
  canEdit: boolean,
  serialize: () => Promise<Binary | null | undefined>,
  onUpdated: (doc: OfficeDocumentItem) => void,
  options: UseOfficeFileShortcuts = {},
) {
  const workspaceApi = useOfficeStorage();
  const [message, setMessage] = useState("편집기 준비 중...");
  const [failed, setFailed] = useState(false);
  const [saving, setSaving] = useState(false);
  const [dirty, setDirty] = useState(false);
  const [autoSaveEnabled, setAutoSaveEnabled] = useState(true);
  const [lastSavedAt, setLastSavedAt] = useState("");

  const cacheScope = useContext(OfficeCacheScope) || workspaceApi.recoveryScope;
  const {saveRevisionSnapshot} = useMemo(() => createWorkspaceMeta(cacheScope), [cacheScope]);
  const scope = !(typeof __HANABOK_HOST_PACKAGE__ !== "undefined" && __HANABOK_HOST_PACKAGE__) && canEdit && workspaceApi.recoveryScope;
  const [seconds, setSeconds] = useState(8);
  const [warning, setWarning] = useState("");
  const session = useRef("");
  const stagedRevision = useRef(-1);
  const baseHash = useRef(Promise.resolve(""));
  const openedEtag = useRef("");
  const rememberOriginal = useCallback((buffer: ArrayBuffer, etag: string) => {
    openedEtag.current = etag;
    if (scope) baseHash.current = fileSha256(new Uint8Array(buffer)).catch(() => "");
    session.current = "";
    stagedRevision.current = -1;
  }, [scope]);

  const [comparison, setComparison] = useState<import("./VersionComparison").Snapshot>();
  const [events, setEvents] = useState<ConflictEvent[]>([]);
  useEffect(() => { setComparison(undefined); setEvents([]); }, [doc.id, workspaceApi, canEdit]);
  const propertyDraft = useRef<{ id: number; version: number; model: Properties } | null>(null);
  const pending = useRef(false);
  const editRevision = useRef(0);
  const validation = useRef<AbortController | null>(null);
  useEffect(() => () => validation.current?.abort(), [doc.id, doc.version, canEdit, workspaceApi]);
  const savedVersion = useRef<number | null>(null);
  const latest = useRef(doc);
  latest.current = doc;

  const autoSaveTimerRef = useRef<number | null>(null);
  const optionsRef = useRef(options);
  optionsRef.current = options;

  const clearAutoSaveTimer = useCallback(() => {
    if (autoSaveTimerRef.current !== null) {
      window.clearTimeout(autoSaveTimerRef.current);
      autoSaveTimerRef.current = null;
    }
  }, []);

  const reportError = useCallback((error: unknown) => {
    setFailed(true);
    const raw = error instanceof Error ? error.message : "";
    if (/Failed to fetch dynamically imported module|Importing a module script failed|error loading dynamically imported module|ChunkLoadError/i.test(raw)) {
      setMessage("새 버전이 배포되어 모듈을 불러오지 못했습니다. 페이지를 새로고침(Ctrl+F5)해 주세요.");
      return;
    }
    setMessage(raw || "파일 처리에 실패했습니다.");
  }, []);

  const write = useCallback(
    async (mode: "save" | "copy" | "original" | "compare", supplied?: Binary, isAuto = false, restore?: RecoveryDraft) => {
      if (restore && (pending.current || !scope || (dirty && (restore.key !== session.current || restore.revision !== editRevision.current)))) throw new Error("현재 변경 사항을 먼저 저장하세요.");
      if (pending.current || (!canEdit && mode !== "original")) return;
      if (isAuto && optionsRef.current.composing) return;
      const prepareEdit = optionsRef.current.prepareEdit;
      if (mode === "save") clearAutoSaveTimer();
      const autoStart = isAuto ? performance.now() : null;
      pending.current = true;
      setSaving(true);
      setFailed(false);
      setMessage(
        mode === "save"
          ? isAuto
            ? "자동 저장 중..."
            : "저장 중..."
          : "다운로드 준비 중...",
      );
      const current = latest.current;
      const expectedEtag = current.remote_etag || openedEtag.current;
      const draft = restore ? null : propertyDraft.current;
      const revision = editRevision.current;
      let candidate: Uint8Array | undefined;
      const controller = new AbortController();
      validation.current = controller;
      try {
        let data =
          mode === "original"
            ? (await workspaceApi.getDocumentBytes(current.id)).buffer
            : (supplied ?? (await serialize()));
        if (!data?.byteLength) {
          throw new Error(
            mode === "original" ? "아직 저장된 원본이 없습니다." : "파일을 생성하지 못했습니다.",
          );
        }
        if (mode !== "original" && !restore && prepareEdit) data = await prepareEdit(new Uint8Array(data));
        if (mode !== "original" && draft?.id === current.id && draft.version === current.version) {
          const { applyProperties } = await import("../adapters/office/documentProperties");
          data = applyProperties(new Uint8Array(data), draft.model);
        }
        if (mode === "compare") {
          controller.signal.throwIfAborted();
          setComparison({doc:current, bytes:new Uint8Array(data)});
          setMessage("버전 비교");
          return;
        }
        if (mode !== "save") {
          download(data, current.title, format.toLowerCase());
          setMessage(mode === "original" ? "저장된 원본 다운로드" : "현재 편집본 다운로드");
          return;
        }
        // Snapshot the exact view before awaiting storage or worker I/O.
        const outBytes = new Uint8Array(data instanceof Uint8Array ? data : new Uint8Array(data));
        controller.signal.throwIfAborted();
        candidate = outBytes;
        let staged = restore;
        if (scope && !restore) {
          try {
            session.current ||= crypto.randomUUID();
            const result = await stageDraft(scope, session.current, current, await baseHash.current, outBytes, revision);
            staged = result.draft;
            stagedRevision.current = revision;
            setWarning(result.warning);
            if (isAuto && !navigator.onLine) {
              setMessage("기기 초안 저장 완료 · 재연결 후 저장하세요. " + result.warning);
              return;
            }
          } catch (error) {
            setWarning(error instanceof Error ? error.message : "기기 초안 저장 실패");
            if (isAuto && !navigator.onLine) throw error;
          }
        }
        const [{ validateOfficeSave }, original] = await Promise.all([
          import("../adapters/office/validateOfficeOpen"),
          workspaceApi.getDocumentBytes(current.id),
        ]);
        controller.signal.throwIfAborted();
        checkOriginal({...current, remote_etag:expectedEtag}, original);
        if (restore && (!matchesDraft(restore, current, await fileSha256(new Uint8Array(original.buffer))) ||
            restore.digest !== await fileSha256(outBytes) || editRevision.current !== revision))
          throw new Error("원본 또는 초안이 변경되었습니다. 초안을 내려받으세요.");
        await validateOfficeSave(original.buffer, outBytes.buffer, format.toLowerCase() as "docx" | "xlsx" | "pptx", controller.signal);
        controller.signal.throwIfAborted();
        if (latest.current.id !== current.id || latest.current.version !== current.version) return;
        const { document } = await workspaceApi.saveDocumentBytes(
          current.id,
          outBytes,
          {
            expectedTitle: current.title,
            expectedEtag,
            note: isAuto ? `BetterOffice ${format} 자동 저장` : `BetterOffice ${format} 저장`,
          },
        );
        // CORE-03: 버전 히스토리 복원용 로컬 스냅샷 저장
        void saveRevisionSnapshot({
          docId: document.id,
          version: document.version,
          fileSize: outBytes.byteLength,
          note: isAuto ? `${format} 자동 저장` : `${format} 수동 저장`,
          createdAt: document.updated_at,
          encoding: "base64",
          content: encodeBytesToBase64(outBytes),
        }).catch(() => {});
        // Acknowledging our own write must not remount the editor or discard later edits.
        const activeDraft = propertyDraft.current;
        if (activeDraft?.id === document.id) {
          activeDraft.version = document.version;
          if (draft?.model.extras.length) activeDraft.model.hasCustomPart = true;
        }
        openedEtag.current = document.remote_etag;
        if (restore) propertyDraft.current = null;
        if (scope) {
          baseHash.current = fileSha256(outBytes).catch(() => "");
          if (staged) void removeDraft(scope, staged).catch(() => setWarning("저장된 초안을 정리하지 못했습니다."));
        }
        savedVersion.current = restore ? null : document.version;
        latest.current = document;
        onUpdated(document);
        const changed = editRevision.current !== revision;
        setDirty(changed);
        const nowLabel = new Date().toLocaleTimeString("ko-KR");
        setLastSavedAt(nowLabel);
        setMessage(changed ? "저장 후 변경 사항 있음" : `${isAuto ? "자동 저장 완료" : "저장 완료"} (v${document.version} · ${nowLabel})`);
      } catch (error) {
        if (!controller.signal.aborted) {
          reportError(error);
          const reason = conflictReason(error);
          if (reason && candidate) {
            const editDetail = reason === "changed" ? readEditDetail(error) : undefined;
            const event = {id:current.id, version:current.version, at:new Date().toISOString(), reason, editDetail};
            setEvents(list => [event, ...list].slice(0, 20));
            if (!restore) setComparison({doc:current, bytes:candidate, reason, editDetail});
            void Promise.resolve().then(() => workspaceApi.onVersionConflict?.(event))
              .catch(() => setMessage("저장 충돌 · 감사 기록 전송 실패"));
          }
        }
        if (restore) throw error;
      } finally {
        validation.current = null;
        pending.current = false;
        setSaving(false);
        if (autoStart !== null && typeof performance.measure === "function") {
          const name = "hanabok.autosave." + format;
          performance.clearMeasures(name);
          performance.measure(name, {start:autoStart});
        }
      }
    },
    [saveRevisionSnapshot, scope, dirty, canEdit, clearAutoSaveTimer, format, onUpdated, reportError, serialize, workspaceApi],
  );

  const markDirty = useCallback(() => {
    if (!canEdit) return;
    editRevision.current++;
    setDirty(true);
    setFailed(false);
    setMessage("변경 사항 있음");
    if (!autoSaveEnabled) return;
    clearAutoSaveTimer();
    const delay = scope && !navigator.onLine ? seconds * 1000 : optionsRef.current.autoSaveDelayMs ?? 8000;
    autoSaveTimerRef.current = window.setTimeout(() => {
      autoSaveTimerRef.current = null;
      void write("save", undefined, true);
    }, delay);
  }, [scope, seconds, autoSaveEnabled, canEdit, clearAutoSaveTimer, write]);

  useEffect(() => {
    if (!autoSaveEnabled || comparison || options.composing) {
      clearAutoSaveTimer();
    } else if (dirty && stagedRevision.current !== editRevision.current && canEdit && !pending.current && !failed) {
      const delay = scope && !navigator.onLine ? seconds * 1000 : optionsRef.current.autoSaveDelayMs ?? 8000;
      clearAutoSaveTimer();
      autoSaveTimerRef.current = window.setTimeout(() => {
        autoSaveTimerRef.current = null;
        void write("save", undefined, true);
      }, delay);
    }
    return clearAutoSaveTimer;
  }, [options.composing, comparison, scope, seconds, autoSaveEnabled, canEdit, clearAutoSaveTimer, dirty, failed, saving, write]);

  const editorRoot = useRef<HTMLElement>(null);
  // CORE-02: 표준 키보드 단축키 (Ctrl/Cmd + S / P / F / H) 통일
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod || e.altKey || e.shiftKey || !editorShortcut(editorRoot.current,e)) return;
      const key = e.key.toLowerCase();
      if (key === "s") {
        e.preventDefault();
        if (canEdit) void write("save");
        else setMessage("읽기 전용 문서입니다. 저장하려면 편집 권한이 필요합니다.");
      } else if (key === "p" && optionsRef.current.onPrint) {
        e.preventDefault();
        optionsRef.current.onPrint();
      } else if (key === "f" && optionsRef.current.onFind) {
        e.preventDefault();
        optionsRef.current.onFind();
      } else if (key === "h" && optionsRef.current.onReplace) {
        e.preventDefault();
        optionsRef.current.onReplace();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [canEdit, write]);

  return {
    editorRoot, message,
    setMessage,
    failed,
    setFailed,
    saving,
    dirty,
    markDirty,
    autoSaveEnabled,
    setAutoSaveEnabled,
    lastSavedAt,
    versions: canEdit ? {
      compare: () => write("compare"),
      close: () => setComparison(undefined),
      events,
      snapshot: comparison && comparison.doc.id === doc.id ? comparison : undefined,
      read: () => workspaceApi.getDocumentBytes(doc.id),
      copy: "uploadDocument" in workspaceApi ? (bytes:Uint8Array) => saveSeparate(workspaceApi, doc, bytes) : undefined,
      download: (bytes:Uint8Array) => download(bytes, doc.title + " (사본)", format.toLowerCase()),
    } : undefined,
    rememberOriginal,
    recovery: scope ? {
      scope, seconds, setSeconds, warning,
      async eligible(row: RecoveryDraft) {
        return matchesDraft(row, latest.current, await baseHash.current) &&
          (!dirty || (row.key === session.current && row.revision === editRevision.current));
      },
      restore: (row: RecoveryDraft) => write("save", row.bytes, false, row),
      download: (row: RecoveryDraft) => download(row.bytes, row.title, row.doc_type.toLowerCase()),
    } : undefined,
    async prepareCopy(data:Uint8Array) {
      const draft=propertyDraft.current;
      const output=await optionsRef.current.prepareEdit?.(data)??data;
      if (draft?.id!==doc.id||draft.version!==doc.version) return output;
      const {applyProperties}=await import("../adapters/office/documentProperties");
      return applyProperties(output,draft.model);
    },
    properties: {
      async load() {
        const draft = propertyDraft.current;
        if (draft?.id === doc.id && draft.version === doc.version) return draft.model;
        const { readProperties } = await import("../adapters/office/documentProperties");
        const { buffer } = await workspaceApi.getDocumentBytes(doc.id);
        const bytes = buffer.byteLength ? buffer : await serialize();
        if (!bytes) throw new Error("문서를 읽을 수 없습니다.");
        return readProperties(new Uint8Array(bytes));
      },
      apply(model: Properties) {
        if (!canEdit) return;
        propertyDraft.current = { id: doc.id, version: doc.version, model };
        markDirty();
      },
    },
    savedVersion,
    write,
    reportError,
  };
}
