import { useEffect, useRef, useState, type FormEvent } from "react";
import { Copy, FolderOpen, KeyRound, Lock, RotateCcw, Save, ShieldCheck, X } from "lucide-react";
import {
  getLocalFileState,
  pickLocalWorkspaceFile,
  resetLocalWorkspace,
  saveEncryptedWorkspaceToFile,
  subscribeLocalWorkspace,
  unlockEncryptedLocalFile,
} from "./localWorkspaceStore";

export function LocalFileBar({ onReload }: { onReload: () => void }) {
  const [fileState, setFileState] = useState(() => getLocalFileState());
  const [status, setStatus] = useState("");
  const [error, setError] = useState("");
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // 저장 암호 입력 모달
  const [saveModalOpen, setSaveModalOpen] = useState(false);
  const [savePassword, setSavePassword] = useState("");
  const [savePasswordConfirm, setSavePasswordConfirm] = useState("");
  const [saving, setSaving] = useState(false);

  // 복구 키 안내 모달 (최초 저장 시 1회 표시)
  const [issuedRecoveryKey, setIssuedRecoveryKey] = useState<string | null>(null);

  // 열기 복호화 모달
  const [pendingEncrypted, setPendingEncrypted] = useState<{
    fileName: string;
    rawText: string;
    handle: FileSystemFileHandle | null;
  } | null>(null);
  const [unlockSecret, setUnlockSecret] = useState("");
  const [unlocking, setUnlocking] = useState(false);

  useEffect(() => {
    return subscribeLocalWorkspace(() => {
      setFileState(getLocalFileState());
    });
  }, []);

  // 저장되지 않은 변경사항이 있을 때 브라우저 탭 닫기 경고
  useEffect(() => {
    function handleBeforeUnload(e: BeforeUnloadEvent) {
      if (!getLocalFileState().dirty) return;
      e.preventDefault();
      e.returnValue = "";
    }
    window.addEventListener("beforeunload", handleBeforeUnload);
    return () => window.removeEventListener("beforeunload", handleBeforeUnload);
  }, []);

  async function handleOpen() {
    setStatus("");
    setError("");
    try {
      const res = await pickLocalWorkspaceFile();
      if (res.status === "needs-password") {
        setPendingEncrypted({
          fileName: res.fileName,
          rawText: res.rawText,
          handle: res.handle,
        });
        setUnlockSecret("");
        return;
      }
      setStatus(`'${res.fileName}' 불러오기 완료 (암호화 파일로 다시 저장하는 것을 권장합니다)`);
      onReload();
    } catch (err) {
      if (err instanceof Error && err.message === "FILE_INPUT_FALLBACK") {
        fileInputRef.current?.click();
        return;
      }
      if (err instanceof DOMException && err.name === "AbortError") return;
      setError(err instanceof Error ? err.message : "로컬 파일을 열지 못했습니다.");
    }
  }

  async function handleFileInputChange(file: File | undefined) {
    if (!file) return;
    setStatus("");
    setError("");
    try {
      const res = await pickLocalWorkspaceFile(file);
      if (res.status === "needs-password") {
        setPendingEncrypted({
          fileName: res.fileName,
          rawText: res.rawText,
          handle: null,
        });
        setUnlockSecret("");
        return;
      }
      setStatus(`'${res.fileName}' 불러오기 완료 (암호화 파일로 다시 저장해 주세요)`);
      onReload();
    } catch (err) {
      setError(err instanceof Error ? err.message : "로컬 파일을 열지 못했습니다.");
    }
  }

  async function handleUnlockSubmit(e: FormEvent) {
    e.preventDefault();
    if (!pendingEncrypted) return;
    setUnlocking(true);
    setError("");
    try {
      const res = await unlockEncryptedLocalFile(
        pendingEncrypted.rawText,
        pendingEncrypted.fileName,
        unlockSecret,
        pendingEncrypted.handle,
      );
      setPendingEncrypted(null);
      setUnlockSecret("");
      setStatus(
        res.unlockedBy === "recovery"
          ? `'${res.fileName}' 복구 키로 복호화 완료! 새 비밀번호로 다시 저장해 주세요.`
          : `'${res.fileName}' 복호화하여 불러왔습니다.`,
      );
      onReload();
    } catch (err) {
      setError(err instanceof Error ? err.message : "복호화에 실패했습니다.");
    } finally {
      setUnlocking(false);
    }
  }

  async function handleSaveSubmit(e: FormEvent) {
    e.preventDefault();
    setError("");
    if (savePassword.trim().length < 6) {
      setError("파일 비밀번호는 6자 이상으로 입력해 주세요.");
      return;
    }
    if (savePassword !== savePasswordConfirm) {
      setError("비밀번호 확인이 일치하지 않습니다.");
      return;
    }
    setSaving(true);
    try {
      const res = await saveEncryptedWorkspaceToFile(savePassword.trim(), false);
      setSaveModalOpen(false);
      setSavePassword("");
      setSavePasswordConfirm("");
      setStatus(`'${res.fileName}'에 AES-256 암호화 저장되었습니다.`);
      if (res.isNewRecoveryKey) {
        setIssuedRecoveryKey(res.recoveryKey);
      }
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") {
        setSaving(false);
        return;
      }
      setError(err instanceof Error ? err.message : "암호화 저장에 실패했습니다.");
    } finally {
      setSaving(false);
    }
  }

  function handleReset() {
    if (!window.confirm("메모리의 로컬 업무 데이터를 초기화할까요? (PC에 저장된 .hanabok 파일은 유지됩니다.)")) {
      return;
    }
    resetLocalWorkspace();
    setStatus("로컬 메모리가 초기화되었습니다.");
    setError("");
    onReload();
  }

  return (
    <>
      <div className="border-b border-sky-200/80 bg-sky-50/90 px-4 py-2 text-xs text-sky-950">
        <div className="mx-auto flex max-w-[1600px] flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2">
            <Lock className="h-4 w-4 text-sky-700" />
            <span className="font-bold">로컬 업무 데이터 (전자결재 · ERP · Members)</span>
            <span className="text-sky-800">
              {fileState.fileName
                ? `열린 파일: ${fileState.fileName}`
                : "메모리 전용 작업 중 (브라우저에 평문을 남기지 않음)"}
            </span>
            {fileState.dirty && (
              <span className="rounded-md bg-amber-100 px-2 py-0.5 font-semibold text-amber-900">
                미저장 변경 있음
              </span>
            )}
            {status && (
              <span className="rounded-md bg-white/90 px-2 py-0.5 font-medium text-teal-800 ring-1 ring-sky-200">
                {status}
              </span>
            )}
            {error && !saveModalOpen && !pendingEncrypted && (
              <span className="rounded-md bg-rose-50 px-2 py-0.5 font-medium text-rose-700 ring-1 ring-rose-200">
                {error}
              </span>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            <input
              ref={fileInputRef}
              type="file"
              accept=".hanabok,.json,application/json,application/octet-stream"
              className="hidden"
              onChange={(e) => {
                void handleFileInputChange(e.target.files?.[0]);
                e.target.value = "";
              }}
            />
            <button
              type="button"
              onClick={() => void handleOpen()}
              className="inline-flex items-center gap-1 rounded-lg bg-white px-2.5 py-1.5 font-semibold text-slate-700 ring-1 ring-slate-200 hover:bg-slate-50"
            >
              <FolderOpen className="h-3.5 w-3.5 text-sky-700" />
              암호화 파일 열기
            </button>
            <button
              type="button"
              onClick={() => {
                setError("");
                setSaveModalOpen(true);
              }}
              className="inline-flex items-center gap-1 rounded-lg bg-sky-700 px-2.5 py-1.5 font-semibold text-white hover:bg-sky-800"
            >
              <Save className="h-3.5 w-3.5" />
              암호화 저장 (.hanabok)
            </button>
            <button
              type="button"
              onClick={handleReset}
              className="inline-flex items-center gap-1 rounded-lg px-2 py-1.5 text-slate-500 hover:bg-white/70 hover:text-slate-800"
              title="메모리 초기화"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              초기화
            </button>
          </div>
        </div>
      </div>

      {/* 암호화 저장 비밀번호 모달 */}
      {saveModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-6 shadow-xl">
            <div className="flex items-center justify-between">
              <h2 className="flex items-center gap-2 text-base font-bold text-slate-900">
                <ShieldCheck className="h-5 w-5 text-sky-700" />
                암호화 파일 저장 (.hanabok)
              </h2>
              <button type="button" onClick={() => setSaveModalOpen(false)} className="text-slate-400 hover:text-slate-700">
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="mt-2 text-xs text-slate-600">
              교적·재정·전자결재 데이터를 <strong>AES-256-GCM</strong>으로 암호화해 PC에 저장합니다.
              비밀번호는 서버로 전송되지 않으며, 저장 시 <strong>비상 복구 키</strong>가 함께 발급됩니다.
            </p>
            {error && <p className="mt-3 rounded-lg bg-rose-50 px-3 py-2 text-xs text-rose-700">{error}</p>}
            <form onSubmit={handleSaveSubmit} className="mt-4 space-y-3 text-xs">
              <label className="block font-medium text-slate-700">
                파일 비밀번호 (6자 이상)
                <input
                  type="password"
                  required
                  minLength={6}
                  autoFocus
                  value={savePassword}
                  onChange={(e) => setSavePassword(e.target.value)}
                  className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
                />
              </label>
              <label className="block font-medium text-slate-700">
                비밀번호 확인
                <input
                  type="password"
                  required
                  minLength={6}
                  value={savePasswordConfirm}
                  onChange={(e) => setSavePasswordConfirm(e.target.value)}
                  className="mt-1 w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
                />
              </label>
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setSaveModalOpen(false)}
                  className="rounded-xl border border-slate-200 px-4 py-2 font-semibold text-slate-600"
                >
                  취소
                </button>
                <button
                  type="submit"
                  disabled={saving}
                  className="rounded-xl bg-sky-700 px-4 py-2 font-semibold text-white hover:bg-sky-800 disabled:opacity-50"
                >
                  {saving ? "암호화 중…" : "암호화하여 저장"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* 암호화 파일 복호화 모달 */}
      {pendingEncrypted && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-6 shadow-xl">
            <div className="flex items-center justify-between">
              <h2 className="flex items-center gap-2 text-base font-bold text-slate-900">
                <KeyRound className="h-5 w-5 text-sky-700" />
                암호화 파일 잠금 해제
              </h2>
              <button
                type="button"
                onClick={() => setPendingEncrypted(null)}
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="mt-2 text-xs text-slate-600">
              <code>{pendingEncrypted.fileName}</code>을(를) 열려면 <strong>파일 비밀번호</strong> 또는{" "}
              <strong>복구 키(HBK-...)</strong>를 입력해 주세요.
            </p>
            {error && <p className="mt-3 rounded-lg bg-rose-50 px-3 py-2 text-xs text-rose-700">{error}</p>}
            <form onSubmit={handleUnlockSubmit} className="mt-4 space-y-3 text-xs">
              <input
                type="password"
                required
                autoFocus
                value={unlockSecret}
                onChange={(e) => setUnlockSecret(e.target.value)}
                placeholder="비밀번호 또는 복구 키 (HBK-XXXX-XXXX-XXXX-XXXX)"
                className="w-full rounded-xl border border-slate-300 px-3 py-2.5 text-sm"
              />
              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setPendingEncrypted(null)}
                  className="rounded-xl border border-slate-200 px-4 py-2 font-semibold text-slate-600"
                >
                  취소
                </button>
                <button
                  type="submit"
                  disabled={unlocking}
                  className="rounded-xl bg-sky-700 px-4 py-2 font-semibold text-white hover:bg-sky-800 disabled:opacity-50"
                >
                  {unlocking ? "복호화 중…" : "잠금 해제"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* 최초 발급 복구 키 보관 안내 모달 */}
      {issuedRecoveryKey && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-6 shadow-xl">
            <h2 className="flex items-center gap-2 text-base font-bold text-slate-900">
              <KeyRound className="h-5 w-5 text-amber-600" />
              비상 복구 키를 안전한 곳에 보관하세요
            </h2>
            <p className="mt-2 text-xs leading-relaxed text-slate-600">
              파일 비밀번호를 잊어버렸을 때 이 <strong>복구 키</strong>로 파일을 열어 새 비밀번호를 설정할 수 있습니다.
              <strong> 비밀번호와 복구 키를 모두 분실하면 누구도 복구할 수 없으니</strong> 종이에 적어 목양실·금고 등 안전한 곳에 보관해 주세요.
            </p>
            <code className="mt-4 block rounded-xl bg-amber-50 px-4 py-3 text-center text-sm font-bold tracking-wider text-amber-950 ring-1 ring-amber-200">
              {issuedRecoveryKey}
            </code>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => void navigator.clipboard.writeText(issuedRecoveryKey)}
                className="inline-flex items-center gap-1 rounded-xl border border-slate-200 px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                <Copy className="h-3.5 w-3.5" /> 복사
              </button>
              <button
                type="button"
                onClick={() => setIssuedRecoveryKey(null)}
                className="rounded-xl bg-slate-900 px-4 py-2 text-xs font-semibold text-white hover:bg-slate-800"
              >
                안전하게 보관했습니다
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}
