import {
  ALL_PERMISSION_KEYS,
  AuthError,
  authenticateRequest,
  computeEffectivePermissions,
  deriveLegacyRoles,
  flattenPermissions,
  getChurchAccess,
  hasChurchPermission,
  isChurchAdmin,
  loadChurchRoles,
  normalizeRoleAssignments,
  SENSITIVE_PERMISSION_KEYS,
  VALID_CHURCH_ID_RE,
  type PermissionKey,
  type RoleAssignment,
} from "../../_lib/authorization";
import type { VerifiedFirebaseToken } from "../../_lib/firebaseAuth";
import { createFirestoreRestStore, type FirestoreStore } from "../../_lib/firestoreRest";
import type { WorkerEnv } from "../../_lib/tenantConfig";

export interface ChurchApiContext {
  request: Request;
  env: WorkerEnv;
  store?: FirestoreStore | null;
  verifyToken?: (token: string, projectId: string) => Promise<VerifiedFirebaseToken>;
}

function getStore(ctx: ChurchApiContext): FirestoreStore {
  const store = ctx.store !== undefined ? ctx.store : createFirestoreRestStore(ctx.env);
  if (!store) {
    throw new AuthError(503, "신뢰 서버 Firestore 연결이 구성되지 않았습니다.");
  }
  return store;
}

function randomId(prefix: string): string {
  const bytes = new Uint8Array(10);
  crypto.getRandomValues(bytes);
  return `${prefix}-${Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("")}`;
}

function errorResponse(err: unknown): Response {
  if (err instanceof AuthError) {
    return Response.json({ error: err.message }, { status: err.status });
  }
  return Response.json(
    { error: err instanceof Error ? err.message : "요청 처리 중 오류가 발생했습니다." },
    { status: 500 },
  );
}

async function requireChurchAdmin(ctx: ChurchApiContext, churchId: string) {
  if (!VALID_CHURCH_ID_RE.test(churchId)) {
    throw new AuthError(400, "유효하지 않은 교회 ID입니다.");
  }
  const store = getStore(ctx);
  const verified = await authenticateRequest(ctx.request, ctx.env, {
    verifyToken: ctx.verifyToken,
  });
  const churchDoc = await store.getDoc(`churches/${churchId}`);
  if (!churchDoc || churchDoc.data.status !== "active") {
    throw new AuthError(404, "활성화된 교회를 찾을 수 없습니다.");
  }
  const access = await getChurchAccess(store, churchId, verified.uid);
  const rolesMap = await loadChurchRoles(store, churchId);
  if (!isChurchAdmin(access, rolesMap)) {
    throw new AuthError(403, "해당 교회의 관리자 권한이 필요합니다.");
  }
  return { store, verified, access: access!, rolesMap, church: churchDoc.data };
}

/**
 * GET /api/churches/:churchId/admin/overview
 */
export async function handleChurchAdminOverview(
  ctx: ChurchApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store, rolesMap, church } = await requireChurchAdmin(ctx, churchId);
    const [accessDocs, deptDocs, inviteDocs, policyDocs, auditDocs, approvalDocs] =
      await Promise.all([
        store.listDocs(`churches/${churchId}/access`),
        store.listDocs(`churches/${churchId}/departments`),
        store.listDocs(`churches/${churchId}/invitations`),
        store.listDocs(`churches/${churchId}/approvalPolicies`),
        store.listDocs(`churches/${churchId}/auditLogs`),
        store.listDocs(`churches/${churchId}/approvals`),
      ]);

    const activeApprovals = approvalDocs
      .filter((d) => d.data.status === "IN_PROGRESS")
      .map((d) => ({ id: d.id, ...d.data }));

    return Response.json({
      church,
      roles: Array.from(rolesMap.values()),
      departments: deptDocs.map((d) => ({ id: d.id, ...d.data })),
      users: accessDocs.map((d) => ({ uid: d.id, ...d.data })),
      invitations: inviteDocs.map((d) => ({ id: d.id, ...d.data })),
      approvalPolicies: policyDocs.map((d) => ({ id: d.id, ...d.data })),
      activeApprovals,
      auditLogs: auditDocs
        .map((d) => ({ id: d.id, ...d.data }))
        .sort((a, b) =>
          String((b as Record<string, unknown>).createdAt ?? "").localeCompare(
            String((a as Record<string, unknown>).createdAt ?? ""),
          ),
        )
        .slice(0, 100),
    });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * GET /api/churches/:churchId/admin/members/search?q=...
 * 이름, 이메일, 교인번호로 현재 교회 교인만 검색합니다. 동명이인은 자동 연결하지 않고 후보 전체를 표시합니다.
 */
export async function handleSearchChurchMembers(
  ctx: ChurchApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store } = await requireChurchAdmin(ctx, churchId);
    const q = (new URL(ctx.request.url).searchParams.get("q") ?? "").trim().toLowerCase();
    const docs = await store.listDocs(`churches/${churchId}/members`);
    const matches = docs
      .map((d) => ({
        id: d.id,
        memberNo: String(d.data.memberNo ?? d.id),
        name: String(d.data.name ?? ""),
        email: String(d.data.email ?? ""),
        phone: String(d.data.phone ?? ""),
        position: String(d.data.position ?? ""),
        linkedUid: typeof d.data.linkedUid === "string" ? d.data.linkedUid : null,
      }))
      .filter((m) => {
        if (!q) return true;
        return (
          m.name.toLowerCase().includes(q) ||
          m.email.toLowerCase().includes(q) ||
          m.memberNo.toLowerCase().includes(q)
        );
      });

    // 동명이인 여부 표시 (자동 연결 방지)
    const nameCounts = new Map<string, number>();
    for (const m of matches) {
      nameCounts.set(m.name, (nameCounts.get(m.name) ?? 0) + 1);
    }
    const members = matches.map((m) => ({
      ...m,
      hasHomonym: (nameCounts.get(m.name) ?? 0) > 1,
    }));

    return Response.json({ members });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/admin/invitations
 * 미가입자를 만료되는 초대로 연결합니다.
 */
export async function handleCreateInvitation(
  ctx: ChurchApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store, verified, rolesMap, church } = await requireChurchAdmin(ctx, churchId);
    const body = (await ctx.request.json().catch(() => ({}))) as {
      targetEmail?: string;
      targetName?: string;
      memberId?: string | null;
      roleAssignments?: RoleAssignment[];
      expiresInDays?: number;
    };

    const targetEmail = String(body.targetEmail ?? "").trim().toLowerCase();
    if (!targetEmail || !targetEmail.includes("@")) {
      return Response.json({ error: "올바른 초대 이메일을 입력해 주세요." }, { status: 400 });
    }

    const roleAssignments = normalizeRoleAssignments(body.roleAssignments);
    for (const a of roleAssignments) {
      if (!rolesMap.has(a.roleId)) {
        return Response.json({ error: `존재하지 않는 역할입니다: ${a.roleId}` }, { status: 400 });
      }
    }

    const days = Math.max(1, Math.min(Number(body.expiresInDays ?? 7) || 7, 30));
    const now = new Date().toISOString();
    const expiresAt = new Date(Date.now() + days * 24 * 60 * 60 * 1000).toISOString();
    const inviteId = randomId("inv");

    const invitation = {
      id: inviteId,
      churchId,
      churchName: String(church.name ?? churchId),
      targetEmail,
      targetName: String(body.targetName ?? "").trim() || targetEmail,
      memberId: typeof body.memberId === "string" && body.memberId.trim() ? body.memberId.trim() : null,
      roleAssignments:
        roleAssignments.length > 0 ? roleAssignments : [{ roleId: "member", departmentId: null }],
      status: "PENDING",
      expiresAt,
      createdBy: verified.uid,
      createdAt: now,
    };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/invitations/${inviteId}`, data: invitation },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "CREATE_INVITATION",
          actorUid: verified.uid,
          targetEmail,
          after: invitation,
          reason: "교인/관리자 초대 생성",
          createdAt: now,
        },
      },
    ]);

    return Response.json({ invitation }, { status: 201 });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/invitations/accept
 * 로그인한 사용자가 만료 전 초대 코드로 교회 소속을 활성화합니다.
 */
export async function handleAcceptInvitation(
  ctx: ChurchApiContext,
  churchId: string,
): Promise<Response> {
  try {
    if (!VALID_CHURCH_ID_RE.test(churchId)) {
      return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
    }
    const store = getStore(ctx);
    const verified = await authenticateRequest(ctx.request, ctx.env, {
      verifyToken: ctx.verifyToken,
    });
    const body = (await ctx.request.json().catch(() => ({}))) as {
      inviteId?: string;
      displayName?: string;
    };
    const inviteId = String(body.inviteId ?? "").trim();
    if (!inviteId) {
      return Response.json({ error: "초대 코드가 필요합니다." }, { status: 400 });
    }

    const inviteDoc = await store.getDoc(`churches/${churchId}/invitations/${inviteId}`);
    if (!inviteDoc) {
      return Response.json({ error: "유효하지 않은 초대 코드입니다." }, { status: 404 });
    }
    const invite = inviteDoc.data;
    if (invite.status !== "PENDING") {
      return Response.json({ error: "이미 사용되었거나 취소된 초대입니다." }, { status: 409 });
    }
    if (typeof invite.expiresAt === "string" && Date.parse(invite.expiresAt) < Date.now()) {
      return Response.json({ error: "만료된 초대 코드입니다." }, { status: 410 });
    }
    if (
      typeof invite.targetEmail === "string" &&
      invite.targetEmail &&
      verified.email &&
      invite.targetEmail.toLowerCase() !== verified.email.toLowerCase()
    ) {
      return Response.json(
        { error: "초대된 이메일 계정으로 로그인해 주세요." },
        { status: 403 },
      );
    }

    const churchDoc = await store.getDoc(`churches/${churchId}`);
    if (!churchDoc || churchDoc.data.status !== "active") {
      return Response.json({ error: "활성화된 교회가 아닙니다." }, { status: 404 });
    }

    const roleAssignments = normalizeRoleAssignments(invite.roleAssignments);
    const rolesMap = await loadChurchRoles(store, churchId);
    const roles = deriveLegacyRoles(roleAssignments, rolesMap);
    const permissions = flattenPermissions(roleAssignments, rolesMap);
    const departmentIds = Array.from(
      new Set(roleAssignments.map((a) => a.departmentId).filter((d): d is string => Boolean(d))),
    );
    const now = new Date().toISOString();

    const accessData = {
      uid: verified.uid,
      active: true,
      memberId: typeof invite.memberId === "string" ? invite.memberId : null,
      displayName:
        body.displayName?.trim() ||
        (typeof invite.targetName === "string" ? invite.targetName : "") ||
        verified.email ||
        verified.uid,
      email: verified.email ?? "",
      roles,
      permissions,
      departmentIds,
      roleAssignments,
      updatedAt: now,
      updatedBy: verified.uid,
    };

    const membershipData = {
      churchId,
      churchName: String(churchDoc.data.name ?? churchId),
      status: "active",
      roleSummary: roleAssignments.map((a) =>
        a.departmentId ? `${a.roleId}@${a.departmentId}` : a.roleId,
      ),
      updatedAt: now,
    };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/access/${verified.uid}`, data: accessData },
      { type: "set", path: `users/${verified.uid}/memberships/${churchId}`, data: membershipData },
      {
        type: "set",
        path: `churches/${churchId}/invitations/${inviteId}`,
        data: { ...invite, status: "ACCEPTED", acceptedByUid: verified.uid, acceptedAt: now },
      },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "ACCEPT_INVITATION",
          actorUid: verified.uid,
          targetUid: verified.uid,
          after: accessData,
          reason: `초대(${inviteId}) 수락`,
          createdAt: now,
        },
      },
    ]);

    return Response.json({ access: accessData, membership: membershipData });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * PUT /api/churches/:churchId/admin/access/:targetUid
 * 교인 연결, 부서별 역할 지정, 소속 중지를 처리하고 소속 문서·색인·감사 이력을 함께 갱신합니다.
 */
export async function handleUpdateChurchAccess(
  ctx: ChurchApiContext,
  churchId: string,
  targetUid: string,
): Promise<Response> {
  try {
    const { store, verified, rolesMap, church } = await requireChurchAdmin(ctx, churchId);
    if (!targetUid || targetUid.includes("/")) {
      return Response.json({ error: "유효하지 않은 사용자 UID입니다." }, { status: 400 });
    }

    const body = (await ctx.request.json().catch(() => ({}))) as {
      active?: boolean;
      memberId?: string | null;
      displayName?: string;
      email?: string;
      roleAssignments?: RoleAssignment[];
      reason?: string;
    };

    const reason = String(body.reason ?? "").trim();
    if (!reason) {
      return Response.json({ error: "권한 변경 사유를 입력해 주세요." }, { status: 400 });
    }

    const existingDoc = await store.getDoc(`churches/${churchId}/access/${targetUid}`);
    const before = existingDoc?.data ?? null;

    const nextActive = body.active !== undefined ? Boolean(body.active) : true;
    const nextAssignments = normalizeRoleAssignments(body.roleAssignments);

    // 1) 역할 유효성 및 자기 민감 권한(재정 지급 확정 등) 직접 부여 금지
    for (const a of nextAssignments) {
      const def = rolesMap.get(a.roleId);
      if (!def) {
        return Response.json({ error: `존재하지 않는 역할입니다: ${a.roleId}` }, { status: 400 });
      }
      if (
        targetUid === verified.uid &&
        (def.restrictedSelfGrant || def.permissions.includes("erp.payment.confirm"))
      ) {
        return Response.json(
          { error: "교회 관리자 본인에게 재정 지급 확정 등 민감 권한을 직접 부여할 수 없습니다." },
          { status: 403 },
        );
      }
    }

    // 2) 마지막 활성 교회 관리자 해제 차단
    const hadAdminBefore =
      before?.active === true &&
      (normalizeRoleAssignments(before.roleAssignments).some((a) => a.roleId === "church_admin") ||
        (Array.isArray(before.roles) && before.roles.includes("CHURCH_ADMIN")));
    const hasAdminAfter =
      nextActive && nextAssignments.some((a) => a.roleId === "church_admin");

    if (hadAdminBefore && !hasAdminAfter) {
      const allAccess = await store.listDocs(`churches/${churchId}/access`);
      const otherActiveAdmins = allAccess.filter((d) => {
        if (d.id === targetUid || d.data.active !== true) return false;
        const assigns = normalizeRoleAssignments(d.data.roleAssignments);
        const legacy = Array.isArray(d.data.roles) ? d.data.roles : [];
        return assigns.some((a) => a.roleId === "church_admin") || legacy.includes("CHURCH_ADMIN");
      });
      if (otherActiveAdmins.length === 0) {
        return Response.json(
          { error: "마지막 활성 교회 관리자는 후임 관리자를 먼저 지정한 뒤 해제할 수 있습니다." },
          { status: 409 },
        );
      }
    }

    const now = new Date().toISOString();
    const roles = nextActive ? deriveLegacyRoles(nextAssignments, rolesMap) : [];
    const permissions = nextActive ? flattenPermissions(nextAssignments, rolesMap) : [];
    const departmentIds = Array.from(
      new Set(nextAssignments.map((a) => a.departmentId).filter((d): d is string => Boolean(d))),
    );

    const nextAccess = {
      uid: targetUid,
      active: nextActive,
      memberId:
        body.memberId !== undefined
          ? body.memberId
          : typeof before?.memberId === "string"
            ? before.memberId
            : null,
      displayName:
        body.displayName?.trim() ||
        (typeof before?.displayName === "string" ? before.displayName : targetUid),
      email:
        body.email?.trim() || (typeof before?.email === "string" ? before.email : ""),
      roles,
      permissions,
      departmentIds,
      roleAssignments: nextAssignments,
      updatedAt: now,
      updatedBy: verified.uid,
    };

    const nextMembership = {
      churchId,
      churchName: String(church.name ?? churchId),
      status: nextActive ? "active" : "suspended",
      roleSummary: nextAssignments.map((a) =>
        a.departmentId ? `${a.roleId}@${a.departmentId}` : a.roleId,
      ),
      updatedAt: now,
    };

    // 진행 중인 결재 중 대상 사용자가 결재자로 포함된 문서 조회 (인수인계 안내용)
    const approvalDocs = await store.listDocs(`churches/${churchId}/approvals`);
    const impactedApprovals = approvalDocs
      .filter((d) => {
        if (d.data.status !== "IN_PROGRESS") return false;
        const steps = Array.isArray(d.data.steps) ? d.data.steps : [];
        return steps.some(
          (s) =>
            s &&
            typeof s === "object" &&
            (s as Record<string, unknown>).approverUid === targetUid &&
            (s as Record<string, unknown>).status === "PENDING",
        );
      })
      .map((d) => ({ id: d.id, title: d.data.title, status: d.data.status }));

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/access/${targetUid}`, data: nextAccess },
      { type: "set", path: `users/${targetUid}/memberships/${churchId}`, data: nextMembership },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: nextActive ? "UPDATE_ACCESS" : "SUSPEND_ACCESS",
          actorUid: verified.uid,
          targetUid,
          before,
          after: nextAccess,
          reason,
          createdAt: now,
        },
      },
    ]);

    return Response.json({
      access: nextAccess,
      membership: nextMembership,
      effectivePermissions: computeEffectivePermissions(nextAssignments, rolesMap),
      impactedApprovals,
    });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * PUT /api/churches/:churchId/admin/approval-policies/:policyId
 * 문서 종류·부서·금액 구간별 기본 결재선을 저장합니다.
 * 중복 금액 구간, 결재자 공석을 차단하고, 버전 증가로 신규 상신부터 적용되도록 보장합니다.
 */
export async function handleUpsertApprovalPolicy(
  ctx: ChurchApiContext,
  churchId: string,
  policyId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requireChurchAdmin(ctx, churchId);
    const body = (await ctx.request.json().catch(() => ({}))) as {
      name?: string;
      docType?: "EXPENSE" | "OFFICIAL" | "GENERAL";
      departmentId?: string;
      minAmount?: number;
      maxAmount?: number | null;
      approverUids?: string[];
      reason?: string;
    };

    const docType = body.docType ?? "EXPENSE";
    const departmentId = String(body.departmentId ?? "").trim();
    if (!departmentId) {
      return Response.json({ error: "대상 부서를 선택해 주세요." }, { status: 400 });
    }
    const minAmount = Number(body.minAmount ?? 0);
    const maxAmount =
      body.maxAmount === null || body.maxAmount === undefined || body.maxAmount === ("" as unknown)
        ? null
        : Number(body.maxAmount);

    if (!Number.isFinite(minAmount) || minAmount < 0) {
      return Response.json({ error: "최소 금액은 0 이상이어야 합니다." }, { status: 400 });
    }
    if (maxAmount !== null && (!Number.isFinite(maxAmount) || maxAmount < minAmount)) {
      return Response.json({ error: "최대 금액은 최소 금액 이상이어야 합니다." }, { status: 400 });
    }

    const approverUids = Array.isArray(body.approverUids)
      ? body.approverUids.map((u) => String(u).trim()).filter(Boolean)
      : [];
    if (approverUids.length === 0) {
      return Response.json({ error: "결재자가 공석입니다. 최소 1명의 결재자를 지정해 주세요." }, { status: 400 });
    }
    if (new Set(approverUids).size !== approverUids.length) {
      return Response.json({ error: "동일한 결재자가 중복 지정되었습니다." }, { status: 400 });
    }

    // 모든 결재자가 현재 교회의 활성 소속이며 해당 부서의 `결재 승인(erp.approval.decide)` 권한을 가졌는지 확인
    const rolesMap = await loadChurchRoles(store, churchId);
    for (const uid of approverUids) {
      const a = await getChurchAccess(store, churchId, uid);
      if (!a?.active) {
        return Response.json(
          { error: `활성 소속이 아닌 결재자(${uid})는 지정할 수 없습니다.` },
          { status: 400 },
        );
      }
      if (!hasChurchPermission(a, rolesMap, "erp.approval.decide", departmentId)) {
        return Response.json(
          { error: `결재 승인 책임 권한이 없는 사용자(${uid})는 결재자로 임명할 수 없습니다.` },
          { status: 400 },
        );
      }
    }

    // 동일 (docType, departmentId) 내 금액 구간 중복 검사
    const allPolicies = await store.listDocs(`churches/${churchId}/approvalPolicies`);
    for (const other of allPolicies) {
      if (other.id === policyId) continue;
      if (other.data.docType !== docType || other.data.departmentId !== departmentId) continue;
      const oMin = Number(other.data.minAmount ?? 0);
      const oMax = other.data.maxAmount === null || other.data.maxAmount === undefined
        ? Number.POSITIVE_INFINITY
        : Number(other.data.maxAmount);
      const nMax = maxAmount === null ? Number.POSITIVE_INFINITY : maxAmount;
      if (minAmount <= oMax && oMin <= nMax) {
        return Response.json(
          { error: `기존 결재선(${other.id}: ${oMin}~${oMax === Infinity ? "무제한" : oMax})과 금액 구간이 겹칩니다.` },
          { status: 409 },
        );
      }
    }

    const existing = await store.getDoc(`churches/${churchId}/approvalPolicies/${policyId}`);
    const nextVersion = Number(existing?.data.version ?? 0) + 1;
    const now = new Date().toISOString();

    const policy = {
      id: policyId,
      name: String(body.name ?? `${departmentId} ${docType} 결재선`).trim(),
      docType,
      departmentId,
      minAmount,
      maxAmount,
      approverUids,
      version: nextVersion,
      updatedAt: now,
      updatedBy: verified.uid,
    };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/approvalPolicies/${policyId}`, data: policy },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "UPSERT_APPROVAL_POLICY",
          actorUid: verified.uid,
          policyId,
          before: existing?.data ?? null,
          after: policy,
          reason: String(body.reason ?? "").trim() || "결재선 정책 저장",
          createdAt: now,
        },
      },
    ]);

    return Response.json({ policy });
  } catch (err) {
    return errorResponse(err);
  }
}

const VALID_ROLE_ID_RE = /^[a-z0-9][a-z0-9_-]{1,39}$/;

/**
 * PUT /api/churches/:churchId/admin/roles/:roleId
 * 교회가 자체 용어(예: 운영위원, 위원장, 장로, 재정집사 등)로 역할(권한 묶음)을 생성·수정합니다.
 */
export async function handleUpsertChurchRole(
  ctx: ChurchApiContext,
  churchId: string,
  roleId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requireChurchAdmin(ctx, churchId);
    const cleanId = roleId.trim().toLowerCase();
    if (!VALID_ROLE_ID_RE.test(cleanId)) {
      return Response.json(
        { error: "역할 ID는 영문 소문자·숫자·하이픈·밑줄 2~40자여야 합니다." },
        { status: 400 },
      );
    }

    const body = (await ctx.request.json().catch(() => ({}))) as {
      name?: string;
      description?: string;
      permissions?: string[];
      reason?: string;
    };

    const name = String(body.name ?? "").trim();
    if (!name || name.length > 40) {
      return Response.json({ error: "역할 이름을 1~40자로 입력해 주세요." }, { status: 400 });
    }

    const allowedSet = new Set<string>(ALL_PERMISSION_KEYS);
    const permissions = Array.isArray(body.permissions)
      ? (Array.from(new Set(body.permissions.filter((p): p is string => typeof p === "string" && allowedSet.has(p)))) as PermissionKey[])
      : [];

    if (permissions.length === 0) {
      return Response.json({ error: "최소 1개 이상의 앱 또는 책임 권한을 선택해 주세요." }, { status: 400 });
    }
    if (cleanId === "church_admin" && !permissions.includes("admin.manage")) {
      return Response.json(
        { error: "church_admin 역할에서는 교회 관리자(admin.manage) 권한을 제거할 수 없습니다." },
        { status: 400 },
      );
    }

    const restrictedSelfGrant = permissions.some((p) => SENSITIVE_PERMISSION_KEYS.has(p));
    const existing = await store.getDoc(`churches/${churchId}/roles/${cleanId}`);
    const now = new Date().toISOString();

    const roleDoc = {
      id: cleanId,
      name,
      description: String(body.description ?? "").trim(),
      permissions,
      restrictedSelfGrant,
      updatedAt: now,
      updatedBy: verified.uid,
    };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/roles/${cleanId}`, data: roleDoc },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "UPSERT_ROLE",
          actorUid: verified.uid,
          roleId: cleanId,
          before: existing?.data ?? null,
          after: roleDoc,
          reason: String(body.reason ?? "").trim() || `역할(${name}) 저장`,
          createdAt: now,
        },
      },
    ]);

    return Response.json({ role: roleDoc });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * DELETE /api/churches/:churchId/admin/roles/:roleId
 */
export async function handleDeleteChurchRole(
  ctx: ChurchApiContext,
  churchId: string,
  roleId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requireChurchAdmin(ctx, churchId);
    const cleanId = roleId.trim().toLowerCase();
    if (cleanId === "church_admin" || cleanId === "member") {
      return Response.json({ error: "기본 필수 역할(church_admin, member)은 삭제할 수 없습니다." }, { status: 400 });
    }
    const existing = await store.getDoc(`churches/${churchId}/roles/${cleanId}`);
    if (!existing) {
      return Response.json({ error: "삭제할 역할을 찾을 수 없습니다." }, { status: 404 });
    }

    const now = new Date().toISOString();
    await store.commitWrites([
      { type: "delete", path: `churches/${churchId}/roles/${cleanId}` },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "DELETE_ROLE",
          actorUid: verified.uid,
          roleId: cleanId,
          before: existing.data,
          reason: "사용자 정의 역할 삭제",
          createdAt: now,
        },
      },
    ]);
    return Response.json({ deleted: cleanId });
  } catch (err) {
    return errorResponse(err);
  }
}
