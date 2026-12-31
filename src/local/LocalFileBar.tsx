import { useEffect, useRef, useState } from "react";
import { FolderOpen, HardDrive, RotateCcw, Save } from "lucide-react";
import {
  getLocalFileName,
  openLocalWorkspaceFile,
  resetLocalWorkspace,
  saveLocalWorkspaceToFile,
  subscribeLocalWorkspace,
} from "./localWorkspaceStore";

export function LocalFileBar({ onReload }: { onReload: () => void }) {
  const [fileName, setFileName] = useState<string | null>(() => getLocalFileName());
  const [status, setStatus] = useState("");
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    return subscribeLocalWorkspace(() => {
      setFileName(getLocalFileName());
    });
  }, []);

  async function handleOpen() {
    setStatus("");
    try {
      const res = await openLocalWorkspaceFile();
      setFileName(res.fileName);
      setStatus(`'${res.fileName}' 파일을 불러왔습니다.`);
      onReload();
    } catch (err) {
      if (err instanceof Error && err.message === "FILE_INPUT_FALLBACK") {
        fileInputRef.current?.click();
        return;
      }
      if (err instanceof DOMException && err.name === "AbortError") return;
      setStatus(err instanceof Error ? err.message : "로컬 파일을 열지 못했습니다.");
    }
  }

  async function handleFileInputChange(file: File | undefined) {
    if (!file) return;
    setStatus("");
    try {
      const res = await openLocalWorkspaceFile(file);
      setFileName(res.fileName);
      setStatus(`'${res.fileName}' 파일을 불러왔습니다.`);
      onReload();
    } catch (err) {
      setStatus(err instanceof Error ? err.message : "로컬 파일을 열지 못했습니다.");
    }
  }

  async function handleSave() {
    setStatus("");
    try {
      const res = await saveLocalWorkspaceToFile(false);
      setFileName(res.fileName);
      setStatus(`'${res.fileName}'에 저장되었습니다.`);
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") return;
      setStatus(err instanceof Error ? err.message : "파일 저장에 실패했습니다.");
    }
  }

  function handleReset() {
    if (!window.confirm("로컬 워크스페이스를 기본 상태로 초기화할까요? (PC에 저장된 파일은 지워지지 않습니다.)")) {
      return;
    }
    resetLocalWorkspace();
    setFileName(null);
    setStatus("로컬 워크스페이스가 초기화되었습니다.");
    onReload();
  }

  return (
    <div className="border-b border-sky-200/80 bg-sky-50/90 px-4 py-2 text-xs text-sky-950">
      <div className="mx-auto flex max-w-[1600px] flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2">
          <HardDrive className="h-4 w-4 text-sky-700" />
          <span className="font-bold">로컬 업무 데이터 (전자결재 · ERP · Members)</span>
          <span className="text-sky-800">
            {fileName ? `연결된 파일: ${fileName}` : "브라우저 임시 저장 중 · PC 파일로 저장해 보관하세요"}
          </span>
          {status && (
            <span className="rounded-md bg-white/80 px-2 py-0.5 font-medium text-teal-800 ring-1 ring-sky-200">
              {status}
            </span>
          )}
        </div>
        <div className="flex flex-wrap items-center gap-1.5">
          <input
            ref={fileInputRef}
            type="file"
            accept=".json,application/json"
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
            로컬 파일 열기
          </button>
          <button
            type="button"
            onClick={() => void handleSave()}
            className="inline-flex items-center gap-1 rounded-lg bg-sky-700 px-2.5 py-1.5 font-semibold text-white hover:bg-sky-800"
          >
            <Save className="h-3.5 w-3.5" />
            업무 데이터 저장 (.hanabok.json)
          </button>
          <button
            type="button"
            onClick={handleReset}
            className="inline-flex items-center gap-1 rounded-lg px-2 py-1.5 text-slate-500 hover:bg-white/70 hover:text-slate-800"
            title="로컬 워크스페이스 초기화"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            초기화
          </button>
        </div>
      </div>
    </div>
  );
}
