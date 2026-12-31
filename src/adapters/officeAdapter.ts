import {
  collection,
  doc,
  getDocs,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
} from "firebase/firestore";
import type { User } from "firebase/auth";
import type { OfficeWorkspacePort } from "../modules/office/adapters/office/storage";
import type {
  OfficeDocType,
  OfficeDocumentDetail,
  OfficeDocumentItem,
} from "../modules/office/types/office";
import { loadLocalWorkspace, updateLocalWorkspace } from "../local/localWorkspaceStore";
import type { TenantStorageClient } from "../storage/storageClient";
import { tenantCollectionPath, type TenantFirebaseBundle } from "../tenant/firebasePool";
import type { ChurchTenantConfig } from "../tenant/types";

interface StoredDocRecord {
  item: OfficeDocumentItem;
  textContent: string;
  binary?: Uint8Array;
  objectKey?: string;
}

const MIME_BY_TYPE: Record<string, string> = {
  HTML: "text/html",
  MD: "text/markdown",
  TXT: "text/plain",
  DOCX: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  XLSX: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  PPTX: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  HWP: "application/x-hwp",
  HWPX: "application/hwp+zip",
  PDF: "application/pdf",
};

function makeInitialDemoDocs(tenant: ChurchTenantConfig): Map<number, StoredDocRecord> {
  const now = new Date().toISOString();
  const sampleHtml = `<h1>${tenant.name} 주간 사역 계획서</h1><p>하나복 공용 웹앱(v2.0)에서 작성된 문서입니다. 실제 운영 시 문서는 교회 전용 Firestore와 ${tenant.storageProvider.toUpperCase()} 버킷에 독립 저장됩니다.</p>`;
  const bytes = new TextEncoder().encode(sampleHtml);
  const item: OfficeDocumentItem = {
    id: 1001,
    title: `${tenant.name} 주간 사역 계획서`,
    doc_type: "HTML",
    doc_type_label: "HTML 문서",
    mime_type: "text/html",
    visibility: "OFFICIAL",
    visibility_label: "공식 문서",
    created_by: { id: 1, username: "admin", display_name: "관리자" },
    department: { id: 1, name: "행정실", code: "ADMIN" },
    storage_provider: tenant.storageProvider,
    storage_folder_id: null,
    file_size: bytes.byteLength,
    content_sha256: "demo-sha256",
    remote_etag: "v1",
    sync_status: "SYNCED",
    version: 1,
    is_starred: true,
    approval_document_id: null,
    last_opened_at: now,
    created_at: now,
    updated_at: now,
  };
  return new Map([[item.id, { item, textContent: sampleHtml, binary: bytes }]]);
}

function guessDocType(fileName: string): OfficeDocType {
  const ext = fileName.split(".").pop()?.toUpperCase() ?? "";
  if (
    ext === "HWP" ||
    ext === "HWPX" ||
    ext === "DOCX" ||
    ext === "XLSX" ||
    ext === "PPTX" ||
    ext === "PDF" ||
    ext === "HTML" ||
    ext === "MD" ||
    ext === "TXT"
  ) {
    return ext;
  }
  return "TXT";
}

function loadInitialLocalDocs(tenant: ChurchTenantConfig): Map<number, StoredDocRecord> {
  const ws = loadLocalWorkspace();
  const map = new Map<number, StoredDocRecord>();
  for (const d of ws.officeDocs) {
    const bytes = new TextEncoder().encode(d.textContent);
    const docType = (d.doc_type as OfficeDocType) || "HTML";
    const item: OfficeDocumentItem = {
      id: d.id,
      title: d.title,
      doc_type: docType,
      doc_type_label: docType,
      mime_type: MIME_BY_TYPE[docType] ?? "text/html",
      visibility: d.visibility,
      visibility_label: d.visibility,
      created_by: { id: 1, username: "local", display_name: "로컬 사용자" },
      department: null,
      storage_provider: tenant.storageProvider,
      storage_folder_id: null,
      file_size: bytes.byteLength,
      content_sha256: "",
      remote_etag: `v${d.version}`,
      sync_status: "SYNCED",
      version: d.version,
      is_starred: d.is_starred,
      approval_document_id: null,
      last_opened_at: d.updated_at,
      created_at: d.created_at,
      updated_at: d.updated_at,
    };
    map.set(d.id, { item, textContent: d.textContent, binary: bytes });
  }
  return map;
}

export function createTenantOfficePort(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
  user: User | null,
  storageClient: TenantStorageClient | null,
): OfficeWorkspacePort {
  const isLocal = Boolean(tenant.isDemo);
  const localStore: Map<number, StoredDocRecord> = isLocal
    ? loadInitialLocalDocs(tenant)
    : new Map();
  let nextId = 2000;
  const colPath = tenantCollectionPath(tenant, "documents");

  function persistLocalDocs() {
    if (!isLocal) return;
    updateLocalWorkspace((ws) => {
      ws.officeDocs = Array.from(localStore.values()).map((r) => ({
        id: r.item.id,
        title: r.item.title,
        doc_type: r.item.doc_type,
        visibility: r.item.visibility,
        textContent: r.textContent,
        version: r.item.version,
        is_starred: r.item.is_starred,
        created_at: r.item.created_at,
        updated_at: r.item.updated_at,
      }));
    });
  }

  async function syncFromFirestore(): Promise<OfficeDocumentItem[]> {
    if (isLocal) {
      return Array.from(localStore.values()).map((r) => r.item);
    }
    if (!firebase) {
      throw new Error("교회 문서 저장소가 연결되지 않았습니다.");
    }
    const q = query(collection(firebase.db, colPath), orderBy("updatedAt", "desc"));
    const snap = await getDocs(q);
    const items: OfficeDocumentItem[] = [];
    localStore.clear();
    snap.forEach((docSnap) => {
      const d = docSnap.data();
      if (d.deleted === true) return;
      const id = typeof d.numericId === "number" ? d.numericId : Number(docSnap.id) || ++nextId;
      const item: OfficeDocumentItem = {
        id,
        title: String(d.title ?? "제목 없음"),
        doc_type: (d.docType as OfficeDocType) ?? "HTML",
        doc_type_label: String(d.docType ?? "HTML"),
        mime_type: MIME_BY_TYPE[String(d.docType ?? "HTML")] ?? "application/octet-stream",
        visibility: (d.visibility as "PRIVATE" | "DEPARTMENT" | "OFFICIAL") ?? "PRIVATE",
        visibility_label: String(d.visibility ?? "PRIVATE"),
        created_by: {
          id: 1,
          username: String(d.ownerEmail ?? d.ownerUid ?? "member"),
          display_name: String(d.ownerName ?? "작성자"),
        },
        department: null,
        storage_provider: tenant.storageProvider,
        storage_folder_id: null,
        file_size: Number(d.fileSize ?? 0),
        content_sha256: String(d.sha256 ?? ""),
        remote_etag: String(d.etag ?? `v${d.version ?? 1}`),
        sync_status: "SYNCED",
        version: Number(d.version ?? 1),
        is_starred: Boolean(d.isStarred),
        approval_document_id: null,
        last_opened_at: null,
        created_at: String(d.createdAtIso ?? new Date().toISOString()),
        updated_at: String(d.updatedAtIso ?? new Date().toISOString()),
      };
      localStore.set(id, {
        item,
        textContent: typeof d.textContent === "string" ? d.textContent : "",
        objectKey: typeof d.objectKey === "string" ? d.objectKey : `office/${id}`,
      });
      items.push(item);
    });
    return items;
  }

  return {
    recoveryScope: `hanabok:${tenant.id}:${user?.uid ?? "demo"}`,

    async listDocuments(params) {
      let docs = await syncFromFirestore();
      if (params?.doc_type) {
        docs = docs.filter((d) => d.doc_type === params.doc_type);
      }
      if (params?.q) {
        const keyword = params.q.toLowerCase();
        docs = docs.filter((d) => d.title.toLowerCase().includes(keyword));
      }
      return { documents: docs };
    },

    async createDocument(payload) {
      const id = ++nextId;
      const now = new Date().toISOString();
      const docType = (payload.doc_type as OfficeDocType) || "HTML";
      const content = payload.content ?? "";
      const bytes = new TextEncoder().encode(content);
      const objectKey = `office/${id}.${docType.toLowerCase()}`;

      const item: OfficeDocumentItem = {
        id,
        title: payload.title,
        doc_type: docType,
        doc_type_label: docType,
        mime_type: MIME_BY_TYPE[docType] ?? "application/octet-stream",
        visibility: (payload.visibility as "PRIVATE" | "DEPARTMENT" | "OFFICIAL") ?? "PRIVATE",
        visibility_label: payload.visibility,
        created_by: {
          id: 1,
          username: user?.email ?? "member",
          display_name: user?.displayName ?? user?.email ?? "작성자",
        },
        department: null,
        storage_provider: tenant.storageProvider,
        storage_folder_id: null,
        file_size: bytes.byteLength,
        content_sha256: "",
        remote_etag: "v1",
        sync_status: "SYNCED",
        version: 1,
        is_starred: false,
        approval_document_id: null,
        last_opened_at: now,
        created_at: now,
        updated_at: now,
      };

      localStore.set(id, { item, textContent: content, binary: bytes, objectKey });
      persistLocalDocs();

      if (firebase && user && !tenant.isDemo) {
        await setDoc(doc(firebase.db, colPath, String(id)), {
          numericId: id,
          title: item.title,
          docType,
          visibility: item.visibility,
          ownerUid: user.uid,
          ownerEmail: user.email ?? "",
          departmentId: payload.department_id ? String(payload.department_id) : null,
          objectKey,
          fileSize: bytes.byteLength,
          textContent: content,
          version: 1,
          etag: "v1",
          deleted: false,
          createdAtIso: now,
          updatedAtIso: now,
          updatedAt: serverTimestamp(),
        });
        if (storageClient && bytes.byteLength > 0) {
          await storageClient.uploadObject(objectKey, bytes, item.mime_type).catch(() => {});
        }
      }

      return { document: item };
    },

    async getDocument(id): Promise<OfficeDocumentDetail> {
      const rec = localStore.get(id);
      if (!rec) throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      return {
        document: rec.item,
        can_edit: true,
        text_content: rec.textContent,
        revisions: [
          {
            version_number: rec.item.version,
            content_sha256: rec.item.content_sha256,
            file_size: rec.item.file_size,
            note: "최신 버전",
            created_at: rec.item.updated_at,
          },
        ],
      };
    },

    async updateDocument(id, payload) {
      const rec = localStore.get(id);
      if (!rec) throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      const now = new Date().toISOString();
      const nextVersion = rec.item.version + 1;
      const nextTitle = payload.title ?? rec.item.title;
      const nextContent = payload.content ?? rec.textContent;
      const bytes = new TextEncoder().encode(nextContent);

      rec.item = {
        ...rec.item,
        title: nextTitle,
        is_starred: payload.is_starred ?? rec.item.is_starred,
        version: nextVersion,
        remote_etag: `v${nextVersion}`,
        file_size: bytes.byteLength,
        updated_at: now,
      };
      rec.textContent = nextContent;
      rec.binary = bytes;
      persistLocalDocs();

      if (firebase && user && !tenant.isDemo) {
        await updateDoc(doc(firebase.db, colPath, String(id)), {
          title: nextTitle,
          textContent: nextContent,
          isStarred: rec.item.is_starred,
          version: nextVersion,
          etag: rec.item.remote_etag,
          fileSize: bytes.byteLength,
          updatedAtIso: now,
          updatedAt: serverTimestamp(),
        });
      }

      return { document: rec.item };
    },

    async deleteDocument(id) {
      localStore.delete(id);
      persistLocalDocs();
      if (firebase && user && !tenant.isDemo) {
        await updateDoc(doc(firebase.db, colPath, String(id)), {
          deleted: true,
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return { ok: true };
    },

    async uploadDocument(payload) {
      const id = ++nextId;
      const now = new Date().toISOString();
      const docType = guessDocType(payload.file.name);
      const bytes = new Uint8Array(await payload.file.arrayBuffer());
      const objectKey = `office/${id}/${payload.file.name}`;

      if (storageClient && firebase && !tenant.isDemo) {
        await storageClient.uploadObject(
          objectKey,
          bytes,
          payload.file.type || MIME_BY_TYPE[docType] || "application/octet-stream",
        );
      }

      const item: OfficeDocumentItem = {
        id,
        title: payload.title || payload.file.name,
        doc_type: docType,
        doc_type_label: docType,
        mime_type: payload.file.type || MIME_BY_TYPE[docType] || "application/octet-stream",
        visibility: (payload.visibility as "PRIVATE" | "DEPARTMENT" | "OFFICIAL") ?? "PRIVATE",
        visibility_label: payload.visibility ?? "PRIVATE",
        created_by: {
          id: 1,
          username: user?.email ?? "member",
          display_name: user?.displayName ?? user?.email ?? "작성자",
        },
        department: null,
        storage_provider: tenant.storageProvider,
        storage_folder_id: null,
        file_size: bytes.byteLength,
        content_sha256: "",
        remote_etag: "v1",
        sync_status: "SYNCED",
        version: 1,
        is_starred: false,
        approval_document_id: null,
        last_opened_at: now,
        created_at: now,
        updated_at: now,
      };

      localStore.set(id, { item, textContent: "", binary: bytes, objectKey });

      if (firebase && user && !tenant.isDemo) {
        await setDoc(doc(firebase.db, colPath, String(id)), {
          numericId: id,
          title: item.title,
          docType,
          visibility: item.visibility,
          ownerUid: user.uid,
          ownerEmail: user.email ?? "",
          objectKey,
          fileSize: bytes.byteLength,
          version: 1,
          etag: "v1",
          deleted: false,
          createdAtIso: now,
          updatedAtIso: now,
          updatedAt: serverTimestamp(),
        });
      }

      return { document: item };
    },

    async getDocumentBytes(id) {
      const rec = localStore.get(id);
      if (!rec) throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      if (!rec.binary && rec.objectKey && storageClient && firebase && !tenant.isDemo) {
        rec.binary = await storageClient.downloadObject(rec.objectKey);
      }
      const bytes = rec.binary ?? new TextEncoder().encode(rec.textContent);
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      return {
        buffer: copy.buffer,
        etag: rec.item.remote_etag,
        title: rec.item.title,
      };
    },

    async saveDocumentBytes(id, bytes, options) {
      const rec = localStore.get(id);
      if (!rec) throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      const now = new Date().toISOString();
      const nextVersion = rec.item.version + 1;
      const objectKey = rec.objectKey ?? `office/${id}.${rec.item.doc_type.toLowerCase()}`;

      if (storageClient && firebase && !tenant.isDemo) {
        await storageClient.uploadObject(objectKey, bytes, rec.item.mime_type);
      }

      rec.binary = new Uint8Array(bytes);
      rec.item = {
        ...rec.item,
        title: options?.expectedTitle ?? rec.item.title,
        version: nextVersion,
        remote_etag: `v${nextVersion}`,
        file_size: bytes.byteLength,
        updated_at: now,
      };

      if (firebase && user && !tenant.isDemo) {
        await updateDoc(doc(firebase.db, colPath, String(id)), {
          version: nextVersion,
          etag: rec.item.remote_etag,
          fileSize: bytes.byteLength,
          updatedAtIso: now,
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }

      return { document: rec.item };
    },

    async getOnlyOfficeConfig() {
      return {
        configured: false,
        detail: "하나복 내장 문서 편집기를 사용합니다.",
      };
    },
  };
}
