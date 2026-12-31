import { getApps, initializeApp, type FirebaseApp } from "firebase/app";
import { getAuth, type Auth } from "firebase/auth";
import {
  collection,
  doc,
  getDoc,
  getDocs,
  getFirestore,
  type Firestore,
} from "firebase/firestore";
import type {
  ChurchAccessGrant,
  ChurchFirebaseConfig,
  ChurchRole,
  ChurchRoleAssignment,
  ChurchTenantConfig,
  PlatformAdminGrant,
  UserChurchMembership,
} from "./types";

export interface TenantFirebaseBundle {
  app: FirebaseApp;
  auth: Auth;
  db: Firestore;
  tenantId: string;
  projectId: string;
  mode: "unified" | "standalone";
}

const VALID_CHURCH_ID_RE = /^[a-z0-9][a-z0-9-]{1,47}$/;

const bundleCache = new Map<string, TenantFirebaseBundle>();
let unifiedBaseCache: {
  key: string;
  app: FirebaseApp;
  auth: Auth;
  db: Firestore;
  projectId: string;
} | null = null;

/**
 * 통합형 Firebase 프로젝트의 공용 App / Auth / Firestore 인스턴스를 반환합니다.
 * 모든 통합 교회는 동일한 인증 세션과 Firestore 연결을 공유하고, 경로·권한으로 격리됩니다.
 */
export function getUnifiedFirebase(
  config: ChurchFirebaseConfig | null | undefined,
  tenantId = "__platform__",
): TenantFirebaseBundle | null {
  if (!config?.apiKey || !config?.projectId || !config?.appId) {
    return null;
  }

  const key = `${config.projectId}:${config.apiKey}:${config.appId}`;
  if (!unifiedBaseCache || unifiedBaseCache.key !== key) {
    const appName = "hanabok-unified";
    const existingApp = getApps().find((a) => a.name === appName);
    const app = existingApp ?? initializeApp(config, appName);
    const auth = getAuth(app);
    const db = getFirestore(app);
    unifiedBaseCache = { key, app, auth, db, projectId: config.projectId };
  }

  return {
    app: unifiedBaseCache.app,
    auth: unifiedBaseCache.auth,
    db: unifiedBaseCache.db,
    tenantId,
    projectId: unifiedBaseCache.projectId,
    mode: "unified",
  };
}

/**
 * 교회의 Firebase 번들을 반환합니다.
 * - 통합형(`tenant.mode === "unified"` 또는 공용 설정이 활성화된 비-데모 교회):
 *   공용 인스턴스를 공유하고 설정 누락 시 루트나 데모로 전환하지 않고 null을 반환합니다.
 * - 독립형: 교회별 고유 app name(`hanabok-tenant-${tenant.id}`)으로 격리된 인스턴스를 사용합니다.
 */
export function getTenantFirebase(
  tenant: ChurchTenantConfig,
  unifiedConfig?: ChurchFirebaseConfig | null,
): TenantFirebaseBundle | null {
  if (tenant.isDemo) {
    return null;
  }

  const useUnified =
    tenant.mode === "unified" ||
    (tenant.mode !== "standalone" && !tenant.firebase && Boolean(unifiedConfig));

  if (useUnified) {
    const sharedConfig = unifiedConfig ?? tenant.firebase;
    return getUnifiedFirebase(sharedConfig, tenant.id);
  }

  if (!tenant.firebase?.apiKey || !tenant.firebase?.projectId) {
    return null;
  }

  const cacheKey = `${tenant.id}:${tenant.firebase.projectId}:${tenant.firebase.apiKey}`;
  const cached = bundleCache.get(cacheKey);
  if (cached) return cached;

  const appName = `hanabok-tenant-${tenant.id}`;
  const existingApp = getApps().find((a) => a.name === appName);
  const app = existingApp ?? initializeApp(tenant.firebase, appName);
  const auth = getAuth(app);
  const db = getFirestore(app);

  const bundle: TenantFirebaseBundle = {
    app,
    auth,
    db,
    tenantId: tenant.id,
    projectId: tenant.firebase.projectId,
    mode: "standalone",
  };
  bundleCache.set(cacheKey, bundle);
  return bundle;
}

/**
 * Firestore 컬렉션 경로를 반환합니다.
 * - 통합형(`mode === "unified"`) 또는 `firestoreLayout === "scoped"`:
 *   반드시 `churches/{churchId}/{collection}`을 강제합니다.
 *   유효한 `churchId`가 없으면 루트로 폴백하지 않고 예외를 발생시킵니다.
 * - 독립 프로젝트(`mode === "standalone"` + `root`): `{collection}`
 */
export function tenantCollectionPath(
  tenant: Pick<ChurchTenantConfig, "id" | "mode" | "firestoreLayout">,
  collectionName: string,
): string {
  const cleanCol = collectionName.replace(/^\/+|\/+$/g, "");
  if (!cleanCol || cleanCol.includes("..")) {
    throw new Error(`유효하지 않은 컬렉션 이름입니다: ${collectionName}`);
  }
  const mustScope = tenant.mode === "unified" || tenant.firestoreLayout === "scoped";
  if (mustScope) {
    if (!VALID_CHURCH_ID_RE.test(tenant.id)) {
      throw new Error(`유효하지 않은 교회 ID로 컬렉션 경로를 생성할 수 없습니다: ${tenant.id}`);
    }
    return `churches/${tenant.id}/${cleanCol}`;
  }
  return cleanCol;
}

function normalizeRoleAssignments(raw: unknown): ChurchRoleAssignment[] {
  if (!Array.isArray(raw)) return [];
  const result: ChurchRoleAssignment[] = [];
  for (const item of raw) {
    if (!item || typeof item !== "object") continue;
    const rec = item as Record<string, unknown>;
    if (typeof rec.roleId !== "string" || !rec.roleId.trim()) continue;
    result.push({
      roleId: rec.roleId.trim(),
      departmentId:
        typeof rec.departmentId === "string" && rec.departmentId.trim()
          ? rec.departmentId.trim()
          : null,
    });
  }
  return result;
}

/**
 * 현재 로그인한 사용자의 교회 소속 및 활성 권한을 조회합니다.
 *
 * 보안 원칙:
 * - 통합형 및 scoped 모드에서는 오직 `churches/{churchId}/access/{uid}`만 조회합니다.
 * - 공용 루트 `access/{uid}`로 절대 재조회(fallback)하지 않습니다.
 * - 문서 없음, 조회 오류, `active !== true`는 모두 접근 거부(null 또는 active=false)로 처리합니다.
 */
export async function fetchChurchAccessGrant(
  tenant: Pick<ChurchTenantConfig, "id" | "mode" | "firestoreLayout">,
  db: Firestore,
  uid: string,
): Promise<ChurchAccessGrant | null> {
  if (!uid || !VALID_CHURCH_ID_RE.test(tenant.id)) {
    return null;
  }

  const isScopedOrUnified =
    tenant.mode === "unified" || tenant.firestoreLayout === "scoped";

  const segments: [string, ...string[]] = isScopedOrUnified
    ? ["churches", tenant.id, "access", uid]
    : ["access", uid];

  try {
    const ref = doc(db, ...segments);
    const snap = await getDoc(ref);
    if (!snap.exists()) {
      return null;
    }
    const data = snap.data();
    if (data.active !== true) {
      return null;
    }

    const roleAssignments = normalizeRoleAssignments(data.roleAssignments);
    const legacyRoles = Array.isArray(data.roles)
      ? (data.roles.filter((r): r is ChurchRole => typeof r === "string") as ChurchRole[])
      : [];
    const departmentIds = Array.isArray(data.departmentIds)
      ? data.departmentIds.filter((d): d is string => typeof d === "string")
      : Array.from(
          new Set(
            roleAssignments
              .map((a) => a.departmentId)
              .filter((d): d is string => Boolean(d)),
          ),
        );

    const permissions = Array.isArray(data.permissions)
      ? data.permissions.filter((p): p is string => typeof p === "string")
      : undefined;

    return {
      active: true,
      memberId: typeof data.memberId === "string" ? data.memberId : null,
      roles: legacyRoles,
      permissions,
      departmentIds,
      roleAssignments,
      displayName:
        typeof data.displayName === "string" ? data.displayName : undefined,
    };
  } catch {
    // 보안 규칙 차단·네트워크 오류 등 어떤 오류에서도 폴백 없이 접근 거부
    return null;
  }
}

/**
 * 교회 선택 목록 표시용 색인(`users/{uid}/memberships`)을 조회합니다.
 * 이 목록은 UI 선택용이며 실제 업무 권한 판단에는 절대 사용하지 않습니다.
 */
export async function fetchUserMemberships(
  db: Firestore,
  uid: string,
): Promise<UserChurchMembership[]> {
  if (!uid) return [];
  try {
    const snap = await getDocs(collection(db, "users", uid, "memberships"));
    const items: UserChurchMembership[] = [];
    snap.forEach((docSnap) => {
      const data = docSnap.data();
      const churchId = typeof data.churchId === "string" ? data.churchId : docSnap.id;
      if (!VALID_CHURCH_ID_RE.test(churchId)) return;
      items.push({
        churchId,
        churchName:
          typeof data.churchName === "string" && data.churchName.trim()
            ? data.churchName.trim()
            : churchId,
        status: data.status === "suspended" ? "suspended" : "active",
        roleSummary: Array.isArray(data.roleSummary)
          ? data.roleSummary.filter((r): r is string => typeof r === "string")
          : undefined,
        updatedAt: typeof data.updatedAt === "string" ? data.updatedAt : undefined,
      });
    });
    return items.filter((m) => m.status === "active");
  } catch {
    return [];
  }
}

/**
 * 하나복 최고관리자(`platformAdmins/{uid}`) 여부를 조회합니다.
 */
export async function fetchPlatformAdminGrant(
  db: Firestore,
  uid: string,
): Promise<PlatformAdminGrant | null> {
  if (!uid) return null;
  try {
    const snap = await getDoc(doc(db, "platformAdmins", uid));
    if (!snap.exists()) return null;
    const data = snap.data();
    if (data.active !== true) return null;
    return {
      active: true,
      level: data.level === "OPERATOR" ? "OPERATOR" : "SUPER_ADMIN",
      displayName: typeof data.displayName === "string" ? data.displayName : undefined,
    };
  } catch {
    return null;
  }
}

/** 테스트 전용: 내부 번들 캐시 초기화 */
export function __resetFirebasePoolForTests(): void {
  bundleCache.clear();
  unifiedBaseCache = null;
}
