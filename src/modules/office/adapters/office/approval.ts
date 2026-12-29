import type { OfficeDocumentItem } from "../../types/office";
import type { OfficeWorkspacePort } from "./storage";
import { fileSha256 } from "./saveIntegrity";

export interface ApprovalCopy {
  documentId:number;
  version:number;
  title:string;
  format:OfficeDocumentItem["doc_type"];
  etag:string;
  bytes:Uint8Array;
  sha256:string;
}

export interface ApprovalRecord extends ApprovalCopy {
  id:string;
  status:"pending"|"approved";
  canCancel:boolean;
}

/** Hosts authorize each operation and atomically recheck the source ETag and digest on submit. */
export interface OfficeApprovalPort {
  get(documentId:number):Promise<ApprovalRecord|null>;
  submit(copy:ApprovalCopy):Promise<void>;
  cancel(documentId:number,approvalId:string):Promise<void>;
  previewBinary?(copy:ApprovalRecord):void;
  simulation?:boolean;
}

export async function freezeApproval(api:OfficeWorkspacePort,doc:OfficeDocumentItem):Promise<ApprovalCopy> {
  const detail=await api.getDocument(doc.id);
  const current=detail.document;
  if(!detail.can_edit || current.version!==doc.version || current.remote_etag!==doc.remote_etag ||
      !current.remote_etag || current.title!==doc.title || current.id!==doc.id)
    throw new Error("문서 상태 또는 권한이 변경되었습니다. 다시 열어 주세요.");
  const {buffer,etag}=await api.getDocumentBytes(doc.id);
  const bytes=new Uint8Array(buffer.slice(0));
  const sha256=await fileSha256(bytes);
  if(etag!==current.remote_etag || (current.content_sha256 && sha256!==current.content_sha256))
    throw new Error("저장본이 변경되어 상신할 수 없습니다.");
  return {documentId:doc.id,version:current.version,title:current.title,format:current.doc_type,etag,bytes,sha256};
}

export async function verifyApproval(record:ApprovalRecord,documentId:number) {
  const copy={...record,bytes:record.bytes.slice()};
  if(copy.documentId!==documentId || await fileSha256(copy.bytes)!==copy.sha256)
    throw new Error("결재 고정본을 확인할 수 없습니다.");
  return copy;
}
