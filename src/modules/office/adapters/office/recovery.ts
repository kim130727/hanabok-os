import type { OfficeDocumentItem } from "../../types/office";
import { fileSha256 } from "./saveIntegrity";

export const draftLimit = 10 * 1024 * 1024;
export const delays = [3, 8, 30, 60];
export type Identity = Pick<OfficeDocumentItem, "id" | "title" | "doc_type" | "version" | "remote_etag">;
export interface RecoveryDraft extends Identity {
  key: string;
  baseHash: string;
  digest: string;
  revision: number;
  savedAt: number;
  bytes: Uint8Array;
}

export function matchesDraft(draft: RecoveryDraft, doc: Identity, hash: string) {
  return !!hash && draft.baseHash === hash && draft.id === doc.id && draft.doc_type === doc.doc_type &&
    draft.title === doc.title && draft.version === doc.version && draft.remote_etag === doc.remote_etag;
}

export function draftWarning(size: number, estimate?: StorageEstimate) {
  if (size > draftLimit) return "초안 한도인 10 MiB를 초과했습니다. 편집본을 내려받으세요.";
  if (estimate?.quota && (estimate.usage ?? 0) + size >= estimate.quota * 0.9)
    return "기기 저장 공간 사용률이 90% 이상입니다. 편집본을 내려받으세요.";
  return "";
}

async function transaction<T>(scope: string, mode: IDBTransactionMode, run: (store: IDBObjectStore) => IDBRequest<T>) {
  if (typeof __HANABOK_HOST_PACKAGE__ !== "undefined" && __HANABOK_HOST_PACKAGE__) throw new Error("Host storage required");
  if (!scope || typeof indexedDB === "undefined") throw new Error("이 환경에서는 기기 초안을 사용할 수 없습니다.");
  const db = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open("hanabok-recovery:" + scope, 1);
    request.onupgradeneeded = () => request.result.createObjectStore("drafts", {keyPath:"key"});
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction("drafts", mode);
      const request = run(tx.objectStore("drafts"));
      tx.oncomplete = () => resolve(request.result);
      tx.onabort = () => reject(tx.error ?? new Error("기기 초안을 저장하지 못했습니다."));
    });
  } finally { db.close(); }
}

export async function listDrafts(scope: string): Promise<RecoveryDraft[]> {
  const rows: RecoveryDraft[] = await transaction(scope, "readonly", s => s.getAll());
  return rows.sort((a,b) => b.savedAt - a.savedAt);
}

export async function removeDraft(scope: string, draft: RecoveryDraft) {
  // Do not remove a newer snapshot written by another open tab.
  await transaction(scope, "readwrite", store => {
    const request = store.get(draft.key);
    request.onsuccess = () => {
      if (request.result?.digest === draft.digest && request.result.savedAt === draft.savedAt)
        store.delete(draft.key);
    };
    return request;
  });
}

export async function stageDraft(scope: string, key: string, doc: Identity, baseHash: string, bytes: Uint8Array, revision: number) {
  const warning = draftWarning(bytes.byteLength, await navigator.storage?.estimate?.().catch(() => undefined));
  if (bytes.byteLength > draftLimit) throw new Error(warning);
  const { id, title, version, doc_type, remote_etag } = doc;
  const draft: RecoveryDraft = { id, title, version, doc_type, remote_etag, baseHash, key, bytes,
    savedAt: Date.now(), revision, digest: await fileSha256(bytes) };
  try {
    await transaction(scope, "readwrite", s => s.put(draft));
  } catch (error) {
    if (error instanceof DOMException && error.name === "QuotaExceededError")
      throw new Error("기기 저장 공간이 부족합니다. 편집본을 내려받으세요.");
    throw new Error("기기 초안을 저장하지 못했습니다. 편집본을 내려받으세요.");
  }
  return { draft, warning };
}
