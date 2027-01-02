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

  submitApproval(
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
    return apiJson<{ approval: AdminApprovalItem }>(
      `/api/churches/${encodeURIComponent(churchId)}/approvals`,
      getIdToken,
      { method: "POST", body: JSON.stringify(payload) },
    );
  },

  decideApproval(
    getIdToken: () => Promise<string | null>,
    churchId: string,
    approvalId: string,
    payload: { decision: "APPROVE" | "REJECT"; comment?: string },
  ) {
    return apiJson<{ approval: AdminApprovalItem; erpPaymentQueued: boolean }>(
      `/api/churches/${encodeURIComponent(churchId)}/approvals/${encodeURIComponent(approvalId)}/decision`,
      getIdToken,
      { method: "POST", body: JSON.stringify(payload) },
    );
  },
};
