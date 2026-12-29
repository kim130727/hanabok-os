import { getApps, initializeApp, type FirebaseApp } from "firebase/app";
import { getAuth, type Auth } from "firebase/auth";
import { doc, getDoc, getFirestore, type Firestore } from "firebase/firestore";
import type { ChurchAccessGrant, ChurchRole, ChurchTenantConfig } from "./types";

export interface TenantFirebaseBundle {
  app: FirebaseApp;
  auth: Auth;
  db: Firestore;
  tenantId: string;
  projectId: string;
}

const bundleCache = new Map<string, TenantFirebaseBundle>();

/**
 * 교회별 독립 Firebase 프로젝트에 동적으로 연결합니다.
 * 각 교회는 고유한 app name(`tenant-${tenant.id}`)으로 격리된 인스턴스를 사용합니다.
 */
export function getTenantFirebase(
  tenant: ChurchTenantConfig,
): TenantFirebaseBundle | null {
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
  };
  bundleCache.set(cacheKey, bundle);
  return bundle;
}

/**
 * Firestore 컬렉션 경로를 반환합니다.
 * - 독립 프로젝트(root): `{collection}`
 * - 하위 경로 호환(scoped, 예: 기존 saenuree3): `churches/{churchId}/{collection}`
 */
export function tenantCollectionPath(
  tenant: ChurchTenantConfig,
  collectionName: string,
): string {
  if (tenant.firestoreLayout === "scoped") {
    return `churches/${tenant.id}/${collectionName}`;
  }
  return collectionName;
}

/**
 * 현재 로그인한 사용자의 교회 소속 및 활성 권한(access/{uid})을 조회합니다.
 */
export async function fetchChurchAccessGrant(
  tenant: ChurchTenantConfig,
  db: Firestore,
  uid: string,
): Promise<ChurchAccessGrant | null> {
  const paths =
    tenant.firestoreLayout === "scoped"
      ? [
          ["churches", tenant.id, "access", uid],
          ["access", uid],
        ]
      : [
          ["access", uid],
          ["churches", tenant.id, "access", uid],
        ];

  for (const segments of paths) {
    try {
      const ref = doc(db, segments[0], ...segments.slice(1));
      const snap = await getDoc(ref);
      if (snap.exists()) {
        const data = snap.data();
        return {
          active: data.active === true,
          roles: Array.isArray(data.roles) ? (data.roles as ChurchRole[]) : [],
          departmentIds: Array.isArray(data.departmentIds)
            ? (data.departmentIds as string[])
            : [],
          displayName:
            typeof data.displayName === "string" ? data.displayName : undefined,
        };
      }
    } catch {
      // 보안 규칙에 의해 차단되었거나 문서가 없는 경우 다음 경로 시도
    }
  }
  return null;
}
