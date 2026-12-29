/**
 * CORE-03 / CORE-04: 브라우저 로컬 버전 스냅샷(IndexedDB) 및 폴더·휴지통 메타데이터(localStorage).
 *
 * - 호스트(`OfficeWorkspacePort`) 계약을 깨뜨리지 않고 버전 히스토리 복원, 폴더 분류,
 *   소프트 삭제(휴지통) 및 복원 기능을 독립 프리뷰와 호스트 환경 모두에서 일관되게 제공한다.
 * - IndexedDB가 없는 환경(Node 테스트 등)에서는 메모리 저장소로 자동 폴백한다.
 */

export interface LocalRevisionSnapshot {
  key: string; // `${docId}:${version}`
  docId: number;
  version: number;
  fileSize: number;
  note: string;
  memo?: string;
  createdAt: string;
  encoding: "utf8" | "base64";
  content: string;
}

export interface TrashedDocMeta {
  docId: number;
  trashedAt: string;
}

const hostPackage = typeof __HANABOK_HOST_PACKAGE__ !== "undefined" && __HANABOK_HOST_PACKAGE__;
const DB_NAME = "hanabok_office_revisions";
const STORE_NAME = "revisions";
const DB_VERSION = 1;
export const MAX_SNAPSHOTS_PER_DOC = 15;

const FOLDERS_KEY = "hanabok_office_folders_v1";
const DOC_FOLDER_MAP_KEY = "hanabok_office_doc_folders_v1";
const TRASH_KEY = "hanabok_office_trash_v1";

export const DEFAULT_FOLDERS = ["예배·주보", "재정·행정", "교육·사역"] as const;

export function encodeBytesToBase64(bytes: Uint8Array): string {
  if (bytes.byteLength === 0) return "";
  const CHUNK = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return btoa(binary);
}

export function decodeBase64ToBytes(base64: string): Uint8Array {
  if (!base64) return new Uint8Array(0);
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

const memorySnapshots = new Map<string, LocalRevisionSnapshot>();
let dbPromise: Promise<IDBDatabase> | null = null;
let useMemoryFallback = hostPackage || typeof indexedDB === "undefined";

function openRevisionDb(): Promise<IDBDatabase | null> {
  if (hostPackage || useMemoryFallback) return Promise.resolve(null);
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          const store = db.createObjectStore(STORE_NAME, { keyPath: "key" });
          store.createIndex("docId", "docId", { unique: false });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error ?? new Error("IndexedDB 열기 실패"));
    });
  }
  return dbPromise.catch(() => {
    useMemoryFallback = true;
    return null;
  });
}

function runIdb<T>(
  db: IDBDatabase,
  mode: IDBTransactionMode,
  fn: (store: IDBObjectStore) => IDBRequest<T>,
): Promise<T> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, mode);
    const req = fn(tx.objectStore(STORE_NAME));
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error("IndexedDB 트랜잭션 실패"));
  });
}

export function createWorkspaceMeta(scope = "") {
  const prefix = scope ? JSON.stringify([scope]) + ":" : "";
  async function writeSnapshot(record: LocalRevisionSnapshot, memoOnly = false) {
    const db = await openRevisionDb();
    function merge(old?: LocalRevisionSnapshot) {
      if (memoOnly) {
        if (!old || old.content !== record.content || old.encoding !== record.encoding)
          throw new Error("버전이 변경되었습니다. 기록을 다시 열어 주세요.");
        return {...old, memo:record.memo?.trim().slice(0,100)};
      }
      return old && old.content === record.content && old.encoding === record.encoding
        ? {...record, memo:old.memo, note:old.note} : record;
    }
    if (!db) {
      memorySnapshots.set(record.key, merge(memorySnapshots.get(record.key)));
      return;
    }
    await new Promise<void>((resolve,reject)=>{
      const tx=db.transaction(STORE_NAME,"readwrite");
      const store=tx.objectStore(STORE_NAME);
      const get=store.get(record.key);
      get.onsuccess=()=>{
        try { store.put(merge(get.result)); }
        catch(error) { reject(error); tx.abort(); }
      };
      tx.oncomplete=()=>resolve();
      tx.onabort=()=>reject(tx.error ?? new Error("버전 저장 실패"));
    });
  }

  async function updateRevisionMemo(snapshot: LocalRevisionSnapshot, memo: string) {
    await writeSnapshot({...snapshot, key:prefix + snapshot.docId + ":" + snapshot.version, memo},true);
  }

  async function saveRevisionSnapshot(
    snapshot: Omit<LocalRevisionSnapshot, "key">,
  ): Promise<void> {
    const record: LocalRevisionSnapshot = {
      ...snapshot,
      key: prefix + `${snapshot.docId}:${snapshot.version}`,
    };
    await writeSnapshot(record);
    const db = await openRevisionDb();

    // 문서당 최대 MAX_SNAPSHOTS_PER_DOC 개만 유지
    const existing = await listRevisionSnapshots(snapshot.docId);
    if (existing.length > MAX_SNAPSHOTS_PER_DOC) {
      const stale = existing.slice(MAX_SNAPSHOTS_PER_DOC);
      for (const item of stale) {
        if (db) await runIdb(db, "readwrite", (store) => store.delete(item.key));
        else memorySnapshots.delete(item.key);
      }
    }
  }

  async function listRevisionSnapshots(docId: number): Promise<LocalRevisionSnapshot[]> {
    const db = await openRevisionDb();
    let items: LocalRevisionSnapshot[];
    if (!db) {
      items = Array.from(memorySnapshots.values()).filter((s) => s.docId === docId);
    } else {
      const start = prefix + docId + ":";
      items = await runIdb<LocalRevisionSnapshot[]>(db, "readonly", (store) =>
        store.getAll(IDBKeyRange.bound(start, start + "\uffff")),
      );
    }
    return items.filter(item => item.key === prefix + `${docId}:${item.version}`).sort((a, b) => b.version - a.version);
  }

  async function deleteRevisionSnapshots(docId: number): Promise<void> {
    const items = await listRevisionSnapshots(docId);
    const db = await openRevisionDb();
    if (!db) {
      for (const item of items) memorySnapshots.delete(item.key);
      return;
    }
    for (const item of items) {
      await runIdb(db, "readwrite", (store) => store.delete(item.key)).catch(() => {});
    }
  }

  function readJsonStorage<T>(key: string, fallback: T): T {
    if (hostPackage || typeof window === "undefined") return fallback;
    try {
      const raw = window.localStorage.getItem(key);
      return raw ? (JSON.parse(raw) as T) : fallback;
    } catch {
      return fallback;
    }
  }

  function writeJsonStorage(key: string, value: unknown): void {
    if (hostPackage || typeof window === "undefined") return;
    try {
      window.localStorage.setItem(key, JSON.stringify(value));
    } catch {
      // ignore storage quota errors
    }
  }

  function loadFolders(): string[] {
    const stored = readJsonStorage<string[] | null>(FOLDERS_KEY + prefix, null);
    return stored && Array.isArray(stored) ? stored : [...DEFAULT_FOLDERS];
  }

  function saveFolders(folders: string[]): void {
    writeJsonStorage(FOLDERS_KEY + prefix, folders);
  }

  function loadDocFolderMap(): Record<string, string> {
    return readJsonStorage<Record<string, string>>(DOC_FOLDER_MAP_KEY + prefix, {});
  }

  function saveDocFolderMap(map: Record<string, string>): void {
    writeJsonStorage(DOC_FOLDER_MAP_KEY + prefix, map);
  }

  function loadTrashMap(): Record<string, TrashedDocMeta> {
    return readJsonStorage<Record<string, TrashedDocMeta>>(TRASH_KEY + prefix, {});
  }

  function saveTrashMap(map: Record<string, TrashedDocMeta>): void {
    writeJsonStorage(TRASH_KEY + prefix, map);
  }
  return { updateRevisionMemo, saveRevisionSnapshot, listRevisionSnapshots, deleteRevisionSnapshots, loadFolders, saveFolders, loadDocFolderMap, saveDocFolderMap, loadTrashMap, saveTrashMap };
}

export const { saveRevisionSnapshot, listRevisionSnapshots, deleteRevisionSnapshots, loadFolders, saveFolders, loadDocFolderMap, saveDocFolderMap, loadTrashMap, saveTrashMap } = createWorkspaceMeta();
