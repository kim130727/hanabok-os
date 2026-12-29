import type { OfficeStorageAdapter, OfficeWorkspacePort } from "./storage";
import type { OfficeDocumentItem } from "../../types/office";

export type ConflictReason = "changed" | "deleted" | "renamed";
export interface ConflictEvent {
  id: number;
  version: number;
  at: string;
  reason: ConflictReason;
  editDetail?: import("./concurrentEdits").EditDetail;
}

export function conflictReason(error: unknown): ConflictReason | undefined {
  const e = error as {status?:number; code?:string; message?:string} | null;
  if (e?.status === 404 || e?.status === 410) return "deleted";
  if (e?.code === "RENAMED") return "renamed";
  if (e?.status === 409 || e?.status === 412 || e?.code === "CONFLICT" || /\bCONFLICT\b/.test(e?.message ?? "")) return "changed";
}

export function checkOriginal(doc: OfficeDocumentItem, remote: {etag:string; title?:string}) {
  if (remote.title !== undefined && remote.title !== doc.title)
    throw Object.assign(new Error("문서 이름이 변경되었습니다."), {code:"RENAMED"});
  if (!doc.remote_etag || (remote.etag && doc.remote_etag !== remote.etag))
    throw Object.assign(new Error("원본이 변경되어 저장을 중단했습니다. 편집본을 따로 저장하세요."), {status:409});
}

export async function saveSeparate(api: OfficeStorageAdapter, doc: OfficeDocumentItem, bytes: Uint8Array) {
  const workspace = api as Partial<OfficeWorkspacePort>;
  if (!workspace.uploadDocument) throw new Error("이 저장소에서는 사본을 다운로드하세요.");
  const title = doc.title.replace(/\.(docx|xlsx|pptx)$/i, "") + " (사본)";
  const file = new File([new Uint8Array(bytes)], title + "." + doc.doc_type.toLowerCase());
  const { document } = await workspace.uploadDocument({file, title, visibility:"PRIVATE"});
  if (document.id === doc.id) throw new Error("새 문서 번호를 확인하지 못했습니다.");
  return document.id;
}
