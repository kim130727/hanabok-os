import { verifyFirebaseIdToken, type VerifiedFirebaseToken } from "./firebaseAuth";
import type { FirestoreStore } from "./firestoreRest";
import { getUnifiedProjectId, type WorkerEnv } from "./tenantConfig";

export type PermissionKey =
  | "admin.manage"
  | "members.read"
  | "members.write"
  | "members.export"
  | "office.read"
  | "office.write"
  | "office.share"
  | "erp.budget.read"
  | "erp.budget.write"
  | "erp.expense.create"
  | "erp.approval.decide"
  | "erp.payment.confirm";

export interface RoleDefinition {
  id: string;
  name: string;
  description: string;
  permissions: PermissionKey[];
  /** true이면 교회 관리자 본인이 자기 자신에게 직접 부여할 수 없는 민감 권한 */
  restrictedSelfGrant?: boolean;
}

export interface RoleAssignment {
  roleId: string;
  departmentId: string | null;
}

export interface ChurchAccessRecord {
  uid: string;
  active: boolean;
  memberId: string | null;
  displayName?: string;
  email?: string;
  roles: string[];
  departmentIds: string[];
  roleAssignments: RoleAssignment[];
  updatedAt?: string;
  updatedBy?: string;
}

export interface PlatformAdminRecord {
  uid: string;
  active: boolean;
  level: "SUPER_ADMIN" | "OPERATOR";
  displayName?: string;
  email?: string;
}

export const DEFAULT_ROLES_TEMPLATE: RoleDefinition[] = [
  {
    id: "member",
    name: "기본 교인",
    description: "Office 문서 작업 및 전자결재 상신",
    permissions: ["office.read", "office.write", "erp.expense.create"],
  },
  {
    id: "accountant",
    name: "재정 담당",
    description: "Office · 전자결재 · ERP(예산·지출·회계)",
    permissions: [
      "office.read",
      "office.write",
      "erp.expense.create",
      "erp.budget.read",
      "erp.budget.write",
    ],
  },
  {
    id: "approver",
    name: "결재 · 교적 담당",
    description: "Office · 전자결재 · Members · 결재 승인(결재자 임명 가능)",
    permissions: [
      "office.read",
      "office.write",
      "office.share",
      "erp.expense.create",
      "members.read",
      "members.write",
      "erp.approval.decide",
    ],
  },
  {
    id: "payment_confirmer",
    name: "지급 확정 담당",
    description: "ERP 조회 및 최종 승인 지출의 실제 지급 확정 (민감 권한)",
    permissions: ["erp.budget.read", "erp.payment.confirm"],
    restrictedSelfGrant: true,
  },
  {
    id: "members_exporter",
    name: "교적 내보내기 담당",
    description: "Members 조회 및 교적 파일 내보내기 (민감 권한)",
    permissions: ["members.read", "members.export"],
    restrictedSelfGrant: true,
  },
  {
    id: "church_admin",
    name: "교회 관리자",
    description: "가입 승인, 역할·부서 권한, 결재선 관리 (지급 확정 제외)",
    permissions: [
      "admin.manage",
      "members.read",
      "members.write",
      "office.read",
      "office.write",
      "office.share",
      "erp.budget.read",
      "erp.expense.create",
    ],
  },
  {
    id: "pastor",
    name: "담임 · 교역자",
    description: "Office · 전자결재 · Members · 결재 승인",
    permissions: [
      "members.read",
      "members.write",
      "office.read",
      "office.write",
      "office.share",
      "erp.budget.read",
      "erp.expense.create",
      "erp.approval.decide",
    ],
  },
];

export const ALL_PERMISSION_KEYS: PermissionKey[] = [
  "office.read",
  "office.write",
  "office.share",
  "erp.expense.create",
  "erp.budget.read",
  "erp.budget.write",
  "members.read",
  "members.write",
  "erp.approval.decide",
  "erp.payment.confirm",
  "members.export",
  "admin.manage",
];

export const SENSITIVE_PERMISSION_KEYS: ReadonlySet<PermissionKey> = new Set([
  "erp.payment.confirm",
  "members.export",
]);

export const DEFAULT_DEPARTMENTS_TEMPLATE = [
  { id: "general", name: "행정실", code: "GEN" },
  { id: "education", name: "교육부", code: "EDU" },
  { id: "worship", name: "예배부", code: "WOR" },
  { id: "mission", name: "선교부", code: "MIS" },
  { id: "finance", name: "재정부", code: "FIN" },
];

export const VALID_CHURCH_ID_RE = /^[a-z0-9][a-z0-9-]{1,47}$/;

export function extractBearerToken(request: Request): string | null {
  const header = request.headers.get("Authorization") ?? "";
  if (!header.startsWith("Bearer ")) return null;
  const token = header.slice("Bearer ".length).trim();
  return token || null;
}

export async function authenticateRequest(
  request: Request,
  env: WorkerEnv,
  options?: {
    expectedProjectId?: string;
    verifyToken?: (token: string, projectId: string) => Promise<VerifiedFirebaseToken>;
  },
): Promise<VerifiedFirebaseToken> {
  const token = extractBearerToken(request);
  if (!token) {
    throw new AuthError(401, "인증 토큰이 필요합니다.");
  }
  const projectId = options?.expectedProjectId ?? getUnifiedProjectId(env);
  if (!projectId) {
    throw new AuthError(503, "Firebase 프로젝트 설정이 완료되지 않았습니다.");
  }
  try {
    const verifier = options?.verifyToken ?? ((t, p) => verifyFirebaseIdToken(t, p));
    return await verifier(token, projectId);
  } catch (err) {
    throw new AuthError(
      403,
      err instanceof Error ? err.message : "인증 토큰 검증에 실패했습니다.",
    );
  }
}

export class AuthError extends Error {
  readonly status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

export function normalizeRoleAssignments(raw: unknown): RoleAssignment[] {
  if (!Array.isArray(raw)) return [];
  const out: RoleAssignment[] = [];
  const seen = new Set<string>();
  for (const item of raw) {
    if (!item || typeof item !== "object") continue;
    const rec = item as Record<string, unknown>;
    const roleId = typeof rec.roleId === "string" ? rec.roleId.trim() : "";
    if (!roleId) continue;
    const departmentId =
      typeof rec.departmentId === "string" && rec.departmentId.trim()
        ? rec.departmentId.trim()
        : null;
    const key = `${roleId}::${departmentId ?? "*"}`;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({ roleId, departmentId });
  }
  return out;
}

/**
 * 오직 `churches/{churchId}/access/{uid}`만 조회합니다.
 * 공용 루트 `access/{uid}`로 절대 폴백하지 않습니다.
 */
export async function getChurchAccess(
  store: FirestoreStore,
  churchId: string,
  uid: string,
): Promise<ChurchAccessRecord | null> {
  if (!VALID_CHURCH_ID_RE.test(churchId) || !uid) return null;
  const doc = await store.getDoc(`churches/${churchId}/access/${uid}`);
  if (!doc || doc.data.active !== true) return null;
  const roleAssignments = normalizeRoleAssignments(doc.data.roleAssignments);
  const roles = Array.isArray(doc.data.roles)
    ? doc.data.roles.filter((r): r is string => typeof r === "string")
    : [];
  const departmentIds = Array.isArray(doc.data.departmentIds)
    ? doc.data.departmentIds.filter((d): d is string => typeof d === "string")
    : Array.from(
        new Set(
          roleAssignments
            .map((a) => a.departmentId)
            .filter((d): d is string => Boolean(d)),
        ),
      );
  return {
    uid,
    active: true,
    memberId: typeof doc.data.memberId === "string" ? doc.data.memberId : null,
    displayName: typeof doc.data.displayName === "string" ? doc.data.displayName : undefined,
    email: typeof doc.data.email === "string" ? doc.data.email : undefined,
    roles,
    departmentIds,
    roleAssignments,
    updatedAt: typeof doc.data.updatedAt === "string" ? doc.data.updatedAt : undefined,
    updatedBy: typeof doc.data.updatedBy === "string" ? doc.data.updatedBy : undefined,
  };
}

export async function getPlatformAdmin(
  store: FirestoreStore,
  uid: string,
): Promise<PlatformAdminRecord | null> {
  if (!uid) return null;
  const doc = await store.getDoc(`platformAdmins/${uid}`);
  if (!doc || doc.data.active !== true) return null;
  return {
    uid,
    active: true,
    level: doc.data.level === "OPERATOR" ? "OPERATOR" : "SUPER_ADMIN",
    displayName: typeof doc.data.displayName === "string" ? doc.data.displayName : undefined,
    email: typeof doc.data.email === "string" ? doc.data.email : undefined,
  };
}

export async function loadChurchRoles(
  store: FirestoreStore,
  churchId: string,
): Promise<Map<string, RoleDefinition>> {
  const map = new Map<string, RoleDefinition>();
  for (const r of DEFAULT_ROLES_TEMPLATE) {
    map.set(r.id, r);
  }
  const docs = await store.listDocs(`churches/${churchId}/roles`);
  for (const d of docs) {
    const perms = Array.isArray(d.data.permissions)
      ? (d.data.permissions.filter((p): p is PermissionKey => typeof p === "string") as PermissionKey[])
      : [];
    map.set(d.id, {
      id: d.id,
      name: typeof d.data.name === "string" ? d.data.name : d.id,
      description: typeof d.data.description === "string" ? d.data.description : "",
      permissions: perms,
      restrictedSelfGrant: Boolean(d.data.restrictedSelfGrant),
    });
  }
  return map;
}

/**
 * 역할별 부서 범위를 엄격히 평가합니다.
 * 예: [{ roleId: "accountant", departmentId: "education" }, { roleId: "approver", departmentId: "mission" }]
 * -> education 부서에서는 accountant 권한만, mission 부서에서는 approver 권한만 허용됩니다.
 * -> departmentId가 null인 역할은 교회 전체 범위로 적용됩니다.
 */
export function hasChurchPermission(
  access: ChurchAccessRecord | null,
  rolesMap: Map<string, RoleDefinition>,
  permission: PermissionKey,
  targetDepartmentId?: string | null,
): boolean {
  if (!access || !access.active) return false;

  // 레거시 roles 필드 호환 (CHURCH_ADMIN은 admin.manage 등 기본 교회 관리자 권한)
  if (access.roleAssignments.length === 0 && access.roles.includes("CHURCH_ADMIN")) {
    const adminDef = rolesMap.get("church_admin");
    if (adminDef?.permissions.includes(permission)) {
      return true;
    }
  }

  for (const assignment of access.roleAssignments) {
    const roleDef = rolesMap.get(assignment.roleId);
    if (!roleDef) continue;
    if (!roleDef.permissions.includes(permission)) continue;

    // 역할이 특정 부서에 한정된 경우, 대상 부서와 정확히 일치해야 함
    if (assignment.departmentId !== null) {
      if (targetDepartmentId && assignment.departmentId === targetDepartmentId) {
        return true;
      }
      // 대상 부서가 지정되지 않은 일반 조회(예: 목록 화면 접근)에서는 해당 역할을 가진 부서가 하나라도 있으면 허용
      if (!targetDepartmentId) {
        return true;
      }
    } else {
      // 교회 전체 범위 역할
      return true;
    }
  }

  return false;
}

export function isChurchAdmin(
  access: ChurchAccessRecord | null,
  rolesMap: Map<string, RoleDefinition>,
): boolean {
  return hasChurchPermission(access, rolesMap, "admin.manage");
}

/**
 * 저장 전 사용자에게 실제로 부여되는 업무 권한과 대상 부서 미리보기를 계산합니다.
 */
export function computeEffectivePermissions(
  roleAssignments: RoleAssignment[],
  rolesMap: Map<string, RoleDefinition>,
): Array<{ permission: PermissionKey; departments: Array<string | "ALL"> }> {
  const byPerm = new Map<PermissionKey, Set<string | "ALL">>();
  for (const a of roleAssignments) {
    const def = rolesMap.get(a.roleId);
    if (!def) continue;
    for (const perm of def.permissions) {
      if (!byPerm.has(perm)) byPerm.set(perm, new Set());
      byPerm.get(perm)!.add(a.departmentId ?? "ALL");
    }
  }
  return Array.from(byPerm.entries()).map(([permission, set]) => ({
    permission,
    departments: set.has("ALL") ? ["ALL"] : Array.from(set),
  }));
}

export function deriveLegacyRoles(
  roleAssignments: RoleAssignment[],
  rolesMap?: Map<string, RoleDefinition>,
): string[] {
  const roles = new Set<string>();
  for (const a of roleAssignments) {
    const def = rolesMap?.get(a.roleId);
    const perms = def?.permissions ?? [];
    if (a.roleId === "church_admin" || perms.includes("admin.manage")) {
      roles.add("CHURCH_ADMIN");
    }
    if (
      a.roleId === "pastor" ||
      perms.includes("members.write") ||
      perms.includes("members.read")
    ) {
      roles.add("PASTOR");
    }
    if (
      a.roleId === "accountant" ||
      a.roleId === "payment_confirmer" ||
      perms.includes("erp.budget.write") ||
      perms.includes("erp.payment.confirm")
    ) {
      roles.add("FINANCE");
    }
    roles.add("MEMBER");
  }
  if (roles.size === 0) roles.add("MEMBER");
  return Array.from(roles);
}

export function flattenPermissions(
  roleAssignments: RoleAssignment[],
  rolesMap: Map<string, RoleDefinition>,
): PermissionKey[] {
  const set = new Set<PermissionKey>();
  for (const a of roleAssignments) {
    const def = rolesMap.get(a.roleId);
    if (!def) continue;
    for (const p of def.permissions) set.add(p);
  }
  return Array.from(set);
}
