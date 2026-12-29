export type OfficeDocType =
  | "HWP"
  | "HWPX"
  | "DOCX"
  | "XLSX"
  | "PPTX"
  | "PDF"
  | "HTML"
  | "MD"
  | "TXT";

export interface DepartmentMembershipInfo {
  department_id: number;
  department__name: string;
  department__code: string;
  role: string;
  is_primary: boolean;
}

export interface OfficeDocumentItem {
  id: number;
  title: string;
  doc_type: OfficeDocType;
  doc_type_label: string;
  mime_type: string;
  visibility: "PRIVATE" | "DEPARTMENT" | "OFFICIAL";
  visibility_label: string;
  created_by: {
    id: number;
    username: string;
    display_name: string;
  };
  department: {
    id: number;
    name: string;
    code: string;
  } | null;
  storage_provider: string;
  storage_folder_id: number | null;
  file_size: number;
  content_sha256: string;
  remote_etag: string;
  sync_status: string;
  version: number;
  is_starred: boolean;
  approval_document_id: number | null;
  metadata_json?: {
    template_id?: number;
    template_version_id?: number;
    field_bindings?: Record<string, string>;
    [key: string]: unknown;
  };
  last_opened_at: string | null;
  created_at: string;
  updated_at: string;
}

export interface OfficeDocumentRevision {
  version_number: number;
  content_sha256: string;
  file_size: number;
  note: string;
  created_at: string;
}

export interface OfficeDocumentDetail {
  document: OfficeDocumentItem;
  can_edit: boolean;
  text_content: string | null;
  revisions: OfficeDocumentRevision[];
}

export interface OnlyOfficeConfigResponse {
  configured: boolean;
  script_url?: string;
  config?: Record<string, unknown>;
  detail?: string;
}

export interface JsonSchemaProperty {
  type: "string" | "integer" | "boolean";
  title?: string;
  format?: "date";
  enum?: string[];
  default?: string | number | boolean;
  minimum?: number;
  maximum?: number;
  "x-widget"?: "text" | "textarea" | "currency";
  "x-normalize"?: "event_date" | "amount_krw" | "participant_count";
}

export interface TemplateSchemaJson {
  type: "object";
  required?: string[];
  properties: Record<string, JsonSchemaProperty>;
}

export interface TemplateVersionItem {
  id: number;
  version_number: number;
  source_file_id: string;
  source_file_name: string;
  schema_json: TemplateSchemaJson;
  bindings_json: Record<string, { target: string; kind?: string; format?: string }>;
  is_published: boolean;
  created_at: string;
}

export interface DocumentTemplateItem {
  id: number;
  name: string;
  slug: string;
  category: string;
  category_label: string;
  doc_type: OfficeDocType;
  description: string;
  visibility: string;
  requires_approval: boolean;
  department: { id: number; name: string } | null;
  latest_version: TemplateVersionItem | null;
  version_count: number;
  updated_at: string;
}

export interface DocumentSubmissionItem {
  id: number;
  title: string;
  status: string;
  status_label: string;
  template_id: number;
  template_name: string;
  template_slug: string;
  template_version_id: number;
  template_version_number: number;
  doc_type: OfficeDocType;
  requires_approval: boolean;
  created_by: { id: number; username: string; display_name: string };
  department: { id: number; name: string } | null;
  data_json: Record<string, unknown>;
  event_date: string | null;
  amount_krw: number | null;
  participant_count: number | null;
  office_document_id: number | null;
  approval_document_id: number | null;
  field_bindings: Record<string, string>;
  schema_json?: TemplateSchemaJson;
  created_at: string;
  updated_at: string;
}
