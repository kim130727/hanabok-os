import { createContext, useContext } from "react";
import type { OfficeFilePort } from "../../contracts/ports";
import type {
  DocumentSubmissionItem,
  DocumentTemplateItem,
  OfficeDocumentDetail,
  OfficeDocumentItem,
  OnlyOfficeConfigResponse,
  TemplateSchemaJson,
} from "../../types/office";

export interface OfficeStorageAdapter {
  collaboration?: import("./collaboration").OfficeCollaborationPort;
  session?: import("./session").OfficeSessionController | null;
  /** Opt in with a stable, tenant- and user-specific browser storage namespace. */
  recoveryScope?: string;
  onVersionConflict?(event: import("./versionConflict").ConflictEvent): void | Promise<void>;
  getDocumentBytes(id: number): Promise<{ buffer: ArrayBuffer; etag: string; title?: string }>;
  saveDocumentBytes(
    id: number,
    bytes: Uint8Array,
    options?: { expectedEtag?: string; expectedTitle?: string; note?: string },
  ): Promise<{ document: OfficeDocumentItem }>;
  getOnlyOfficeConfig(id: number): Promise<OnlyOfficeConfigResponse>;
  /** Optional direct download URL for host-managed documents (falls back to getDocumentBytes). */
  getDownloadUrl?(id: number): string | undefined;
}

export interface OfficeWorkspacePort extends OfficeStorageAdapter {
  listDocuments(params?: {
    scope?: string;
    doc_type?: string;
    q?: string;
  }): Promise<{ documents: OfficeDocumentItem[] }>;
  createDocument(payload: {
    title: string;
    doc_type: string;
    visibility: string;
    department_id?: number | null;
    content?: string;
  }): Promise<{ document: OfficeDocumentItem }>;
  getDocument(id: number): Promise<OfficeDocumentDetail>;
  updateDocument(
    id: number,
    payload: {
      title?: string;
      content?: string;
      is_starred?: boolean;
      expected_etag?: string;
      note?: string;
    },
  ): Promise<{ document: OfficeDocumentItem }>;
  deleteDocument(id: number): Promise<{ ok: boolean }>;
  /** Implement all three when deleteDocument moves documents to host-managed trash. */
  listTrash?(): Promise<{ documents: OfficeDocumentItem[] }>;
  restoreDocument?(id: number): Promise<void>;
  purgeDocument?(id: number): Promise<{ ok: boolean }>;
  uploadDocument(payload: {
    file: File;
    title?: string;
    visibility?: string;
    department_id?: number | null;
  }): Promise<{ document: OfficeDocumentItem }>;
}

export interface OfficeTemplatesPort {
  listTemplates(): Promise<{ can_manage: boolean; templates: DocumentTemplateItem[] }>;
  createTemplate(payload: {
    name: string;
    slug: string;
    category: string;
    doc_type: string;
    description: string;
    requires_approval: boolean;
    schema_json: TemplateSchemaJson;
    bindings_json: Record<string, { target: string; kind: string; format?: string }>;
  }): Promise<{ template: DocumentTemplateItem }>;
  listSubmissions(params?: {
    template_id?: number;
    q?: string;
  }): Promise<{ submissions: DocumentSubmissionItem[] }>;
  createSubmission(payload: {
    template_version_id: number;
    title?: string;
    department_id?: number | null;
    data_json: Record<string, unknown>;
    create_office_document?: boolean;
  }): Promise<{
    submission: DocumentSubmissionItem;
    office_document: OfficeDocumentItem | null;
  }>;
}

export const OfficeCacheScope = createContext("");
export const OfficeStorage = createContext<OfficeStorageAdapter | null>(null);

export function useOfficeStorage(): OfficeStorageAdapter {
  const storage = useContext(OfficeStorage);
  if (!storage) throw new Error("문서 저장소를 연결해 주세요.");
  return storage;
}

/**
 * contracts/v1 OfficeFilePort 단일 문서 세션을 OfficeStorageAdapter로 감싼다.
 * 웹 데모(createOfficeDemo)와 Windows 로컬 파일 핸들 모두 동일 편집기에 연결할 수 있다.
 */
export function createStorageFromPort(
  initialDoc: OfficeDocumentItem,
  port: OfficeFilePort,
): OfficeStorageAdapter {
  let currentDoc = { ...initialDoc };
  return {
    async getDocumentBytes(id: number) {
      if (id !== currentDoc.id) {
        throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      }
      return port.read();
    },
    async saveDocumentBytes(id: number, bytes: Uint8Array, options = {}) {
      if (id !== currentDoc.id) {
        throw new Error(`문서(${id})를 찾을 수 없습니다.`);
      }
      const saved = await port.save(bytes, options.expectedEtag ?? currentDoc.remote_etag);
      currentDoc = {
        ...currentDoc,
        version: saved.version,
        remote_etag: saved.etag,
        content_sha256: saved.sha256 ?? "",
        file_size: bytes.byteLength,
        updated_at: new Date().toISOString(),
      };
      return { document: { ...currentDoc } };
    },
    async getOnlyOfficeConfig() {
      return { configured: false };
    },
  };
}
