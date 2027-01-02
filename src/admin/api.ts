import type { ChurchRoleAssignment } from "../tenant/types";

export interface AdminRoleDef {
  id: string;
  name: string;
  description: string;
  permissions: string[];
  restrictedSelfGrant?: boolean;
}

export interface AdminDepartment {
  id: string;
  name: string;
  code?: string;
}

export interface AdminChurchSummary {
  id: string;
  name: string;
  subtitle?: string;
  status: "initializing" | "active" | "suspended";
  schemaVersion: number;
  storageProvider: string;
  createdAt?: string;
}

export interface AdminInvitation {
  id: string;
  churchId: string;
  churchName: string;
  targetEmail: string;
  targetName: string;
  memberId: string | null;
  roleAssignments: ChurchRoleAssignment[];
  status: string;
  expiresAt: string;
  createdAt: string;
}

export interface AdminUserAccess {
  uid: string;
  active: boolean;
  memberId: string | null;
  displayName?: string;
  email?: string;
  roles?: string[];
  departmentIds?: string[];
  roleAssignments?: ChurchRoleAssignment[];
  updatedAt?: string;
}

export interface AdminApprovalPolicy {
  id: string;
  name: string;
  docType: "EXPENSE" | "OFFICIAL" | "GENERAL";
  departmentId: string;
  minAmount: number;
  maxAmount: number | null;
  approverUids: string[];
  version: number;
  updatedAt?: string;
}

export interface AdminApprovalItem {
  id: string;
  churchId: string;
  title: string;
  docType: "EXPENSE" | "OFFICIAL" | "GENERAL";
  departmentId: string;
  amount: number;
  description?: string;
  requesterUid: string;
  policyId: string;
  policyVersion: number;
  status: "IN_PROGRESS" | "APPROVED" | "REJECTED";
  currentStepIndex: number;
  steps: Array<{
    stepOrder: number;
    approverUid: string;
    status: "PENDING" | "APPROVED" | "REJECTED";
    decidedAt?: string | null;
    comment?: string;
  }>;
  erpPaymentExpenseId?: string | null;
  createdAt?: string;
  updatedAt?: string;
}

export interface AdminAuditLog {
  id: string;
  action: string;
  actorUid: string;
  targetUid?: string;
  churchId?: string;
  reason?: string;
  createdAt?: string;
  before?: unknown;
  after?: unknown;
}

export interface ChurchAdminOverview {
  church: AdminChurchSummary;
  roles: AdminRoleDef[];
  departments: AdminDepartment[];
  users: AdminUserAccess[];
  invitations: AdminInvitation[];
  approvalPolicies: AdminApprovalPolicy[];
  activeApprovals: AdminApprovalItem[];
  auditLogs: AdminAuditLog[];
}

async function apiJson<T>(
  path: string,
  getIdToken: () => Promise<string | null>,
  init?: RequestInit,
): Promise<T> {
  const token = await getIdToken();
  if (!token) {
    throw new Error("로그인이 필요합니다.");
  }
  const res = await fetch(path, {
    ...init,
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${token}`,
      ...(init?.headers ?? {}),
    },
  });
  const data = (await res.json().catch(() => ({}))) as T & { error?: string };
  if (!res.ok) {
    throw new Error(data.error ?? `요청 실패 (HTTP ${res.status})`);
  }
  return data;
}

// Only accept a correlated OS approval receipt. Never relay raw server text to the UI.
async function approvalRequest<T extends { approval: AdminApprovalItem }>(
  church: string, path: string, token: () => Promise<string | null>, body: object,
): Promise<T> {
  const invalid = () => new Error("결재 처리 결과를 확인할 수 없습니다. 문서 상태를 다시 조회하세요.");
  const result = await apiJson<T & {ok?: boolean; success?: boolean; error?: unknown; status?: string}>(
    path, token, { method: "POST", body: JSON.stringify(body) },
  ).catch(() => { throw invalid(); });
  const doc = result?.approval;
  if (!doc || typeof doc.id !== "string" || !doc.id.trim() || doc.churchId !== church ||
      result.ok === false || result.success === false || result.error ||
      (result.status && !["SUCCEEDED", "OK"].includes(String(result.status).toUpperCase()))) throw invalid();
  return result;
}

export const adminApi = {
  bootstrapPlatformAdmin(
    getIdToken: () => Promise<string | null>,
    payload: { secret: string; displayName?: string },
  ) {
    return apiJson<{ admin: Record<string, unknown> }>("/api/admin/bootstrap", getIdToken, {
      method: "POST",
      body: JSON.stringify(payload),
    });
  },

  listChurches(getIdToken: () => Promise<string | null>) {
    return apiJson<{ churches: AdminChurchSummary[] }>("/api/admin/churches", getIdToken);
  },

  createChurch(
    getIdToken: () => Promise<string | null>,
    payload: {
      churchId?: string;
      name: string;
      subtitle?: string;
      storageProvider?: "b2" | "r2";
      initialAdminEmail?: string;
      initialAdminName?: string;
    },
  ) {
    return apiJson<{ church: AdminChurchSummary; invitation: AdminInvitation }>(
      "/api/admin/churches",
      getIdToken,
      { method: "POST", body: JSON.stringify(payload) },
    );
  },

  updateChurchStatus(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    payload: { status: "active" | "suspended"; reason?: string },
  ) {
    return apiJson<{ church: AdminChurchSummary }>(
      `/api/admin/churches/${encodeURIComponent(churchId)}`,
      getIdToken,
      { method: "PATCH", body: JSON.stringify(payload) },
    );
  },

  listPlatformAuditLogs(getIdToken: () => Promise<string | null>) {
    return apiJson<{ logs: AdminAuditLog[] }>("/api/admin/audit-logs", getIdToken);
  },

  getChurchOverview(getIdToken: () => Promise<string | null>, churchId: string) {
    return apiJson<ChurchAdminOverview>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/overview`,
      getIdToken,
    );
  },

  searchMembers(getIdToken: () => Promise<string | null>, churchId: string, q: string) {
    return apiJson<{
      members: Array<{
        id: string;
        memberNo: string;
        name: string;
        email: string;
        phone: string;
        position: string;
        linkedUid: string | null;
        hasHomonym: boolean;
      }>;
    }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/members/search?q=${encodeURIComponent(q)}`,
      getIdToken,
    );
  },

  createInvitation(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    payload: {
      targetEmail: string;
      targetName?: string;
      memberId?: string | null;
      roleAssignments: ChurchRoleAssignment[];
      expiresInDays?: number;
    },
  ) {
    return apiJson<{ invitation: AdminInvitation }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/invitations`,
      getIdToken,
      { method: "POST", body: JSON.stringify(payload) },
    );
  },

  acceptInvitation(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    payload: { inviteId: string; displayName?: string },
  ) {
    return apiJson<{ access: AdminUserAccess }>(
      `/api/churches/${encodeURIComponent(churchId)}/invitations/accept`,
      getIdToken,
      { method: "POST", body: JSON.stringify(payload) },
    );
  },

  updateChurchAccess(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    targetUid: string,
    payload: {
      active: boolean;
      memberId?: string | null;
      displayName?: string;
      email?: string;
      roleAssignments: ChurchRoleAssignment[];
      reason: string;
    },
  ) {
    return apiJson<{
      access: AdminUserAccess;
      impactedApprovals: Array<{ id: string; title: string; status: string }>;
    }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/access/${encodeURIComponent(targetUid)}`,
      getIdToken,
      { method: "PUT", body: JSON.stringify(payload) },
    );
  },

  upsertApprovalPolicy(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    policyId: string,
    payload: {
      name: string;
      docType: "EXPENSE" | "OFFICIAL" | "GENERAL";
      departmentId: string;
      minAmount: number;
      maxAmount: number | null;
      approverUids: string[];
      reason?: string;
    },
  ) {
    return apiJson<{ policy: AdminApprovalPolicy }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/approval-policies/${encodeURIComponent(policyId)}`,
      getIdToken,
      { method: "PUT", body: JSON.stringify(payload) },
    );
  },

  upsertChurchRole(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    roleId: string,
    payload: {
      name: string;
      description?: string;
      permissions: string[];
      reason?: string;
    },
  ) {
    return apiJson<{ role: AdminRoleDef }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/roles/${encodeURIComponent(roleId)}`,
      getIdToken,
      { method: "PUT", body: JSON.stringify(payload) },
    );
  },

  deleteChurchRole(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    roleId: string,
  ) {
    return apiJson<{ deleted: string }>(
      `/api/churches/${encodeURIComponent(churchId)}/admin/roles/${encodeURIComponent(roleId)}`,
      getIdToken,
      { method: "DELETE" },
    );
  },

  listApprovals(getIdToken: () => Promise<string | null>, churchId: string, mine = false) {
    return apiJson<{ approvals: AdminApprovalItem[] }>(
      `/api/churches/${encodeURIComponent(churchId)}/approvals${mine ? "?mine=true" : ""}`,
      getIdToken,
    );
  },

  async submitApproval(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    payload: {
      requestId?: string;
      title: string;
      docType: "EXPENSE" | "OFFICIAL" | "GENERAL";
      departmentId: string;
      amount: number;
      description?: string;
    },
  ) {
    const result = await approvalRequest<{ approval: AdminApprovalItem }>(
      churchId, `/api/churches/${encodeURIComponent(churchId)}/approvals`, getIdToken, payload,
    );
    if (result.approval.docType !== payload.docType || result.approval.departmentId !== payload.departmentId ||
        (payload.docType === "EXPENSE" && result.approval.amount !== payload.amount) ||
        !["IN_PROGRESS","APPROVED"].includes(result.approval.status)) {
      throw new Error("상신 문서가 요청과 일치하지 않습니다.");
    }
    return result;
  },

  async decideApproval(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    approvalId: string,
    payload: { decision: "APPROVE" | "REJECT"; comment?: string },
  ) {
    const result = await approvalRequest<{ approval: AdminApprovalItem; erpPaymentQueued: boolean }>(
      churchId, `/api/churches/${encodeURIComponent(churchId)}/approvals/${encodeURIComponent(approvalId)}/decision`,
      getIdToken, payload,
    );
    const doc = result.approval;
    const valid = payload.decision === "REJECT" ? doc.status === "REJECTED"
      : doc.status === "APPROVED" || (doc.status === "IN_PROGRESS" &&
        doc.currentStepIndex > 0 && doc.steps?.[doc.currentStepIndex - 1]?.status === "APPROVED");
    if (doc.id !== approvalId || !valid || typeof result.erpPaymentQueued !== "boolean" ||
        (result.erpPaymentQueued && (doc.status !== "APPROVED" || doc.docType !== "EXPENSE" || !doc.erpPaymentExpenseId))) {
      throw new Error("결재 문서 또는 처리 상태가 일치하지 않습니다.");
    }
    return result;
  },
};
