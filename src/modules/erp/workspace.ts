export interface ApprovalSummaryItem {
  id: number;
  title: string;
  status: string;
  status_label: string;
  created_by: string;
  updated_at: string;
  legacy_url?: string;
  detail_url?: string;
}

export type RequestApi = <T>(path: string, init?: RequestInit) => Promise<T>;
export function workspace(apiRequest: RequestApi) {
  return {
    approvalsSummary() {
      return apiRequest<{
        inbox: ApprovalSummaryItem[];
        my_documents: ApprovalSummaryItem[];
        received: ApprovalSummaryItem[];
        completed: ApprovalSummaryItem[];
        rejected: ApprovalSummaryItem[];
        legacy_links: Record<string, string>;
      }>("/api/v1/approvals/summary/");
    },
    approvalSnapshots(id: number) {
      return apiRequest<{
        approval_document_id: number;
        status: string;
        status_label: string;
        snapshots: Array<{
          id: number;
          document_id: number;
          document_title: string;
          version_number: number;
          content_sha256: string;
          file_size: number;
          snapshot_json: unknown;
          note: string;
          created_at: string;
        }>;
      }>("/api/v1/approvals/" + id + "/snapshots/");
    },
    userDirectory() {
      return apiRequest<{
        users: Array<{
          id: number;
          username: string;
          display_name: string;
          is_chair: boolean;
        }>;
      }>("/api/v1/users/directory/");
    },

    submitSubmissionForApproval(
      submissionId: number,
      payload: {
        consultants?: number[];
        approvers: number[];
        receivers?: number[];
        title?: string;
        note?: string;
      },
    ) {
      return apiRequest<{
        approval_document: {
          id: number;
          title: string;
          status: string;
          status_label: string;
          detail_url: string;
        };
        snapshot: {
          id: number;
          version_number: number;
          content_sha256: string;
          is_approval_snapshot: boolean;
        } | null;
        submission_status: string;
      }>(`/api/v1/submissions/${submissionId}/submit-approval/`, {
        method: "POST",
        body: JSON.stringify(payload),
      });
    },

    submitDocumentForApproval(
      docId: number,
      payload: {
        consultants?: number[];
        approvers: number[];
        receivers?: number[];
        title?: string;
        content?: string;
      },
    ) {
      return apiRequest<{
        approval_document: {
          id: number;
          title: string;
          status: string;
          status_label: string;
          detail_url: string;
        };
        snapshot: {
          id: number;
          version_number: number;
          content_sha256: string;
          is_approval_snapshot: boolean;
        };
      }>(`/api/v1/documents/${docId}/submit-approval/`, {
        method: "POST",
        body: JSON.stringify(payload),
      });
    },

    actOnApproval(
      approvalId: number,
      action: "approve" | "reject" | "withdraw" | "redraft",
      comment = "",
    ) {
      return apiRequest<{
        approval_document: {
          id: number;
          title: string;
          status: string;
          status_label: string;
        };
      }>(`/api/v1/approvals/${approvalId}/action/`, {
        method: "POST",
        body: JSON.stringify({ action, comment }),
      });
    },
  };
}
