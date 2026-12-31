export interface ServerTenantStorageConfig {
  provider: "b2" | "r2";
  endpoint: string;
  region: string;
  bucket: string;
  accessKeyId: string;
  secretAccessKey: string;
  firebaseProjectId: string;
  /** 공용 버킷 사용 시 서버가 강제할 교회별 키 접두사 (기본값: churches/{churchId}/) */
  sharedBucket?: boolean;
}

export interface UnifiedPublicFirebaseConfig {
  apiKey: string;
  authDomain: string;
  projectId: string;
  appId: string;
  storageBucket?: string;
  messagingSenderId?: string;
}

export interface FirebaseServiceAccountConfig {
  project_id: string;
  client_email: string;
  private_key: string;
}

export interface ServerTenantPublicConfig {
  id: string;
  name: string;
  subtitle?: string;
  homepageUrl?: string;
  accentColor?: string;
  storageProvider: "b2" | "r2" | "local";
  mode?: "unified" | "standalone";
  status?: "initializing" | "active" | "suspended";
  schemaVersion?: number;
  firestoreLayout?: "root" | "scoped";
  firebase: UnifiedPublicFirebaseConfig | null;
}

export interface WorkerEnv {
  TENANT_PUBLIC_JSON?: string;
  TENANT_STORAGE_JSON?: string;
  /** 통합형 공용 Firebase 웹 공개 설정 JSON (apiKey, authDomain, projectId, appId) */
  UNIFIED_FIREBASE_PUBLIC_JSON?: string;
  /** 신뢰 서버용 Google 서비스 계정 JSON (Cloudflare Secret) */
  FIREBASE_SERVICE_ACCOUNT_JSON?: string;
  /** 로컬 개발/테스트용 Firestore Emulator 호스트 (예: 127.0.0.1:8080) */
  FIRESTORE_EMULATOR_HOST?: string;
  /** 최초 최고관리자 1회 지정용 시크릿 (Cloudflare Secret) */
  BOOTSTRAP_ADMIN_SECRET?: string;
  /** 공용 비공개 버킷 설정 JSON (선택: 교회별 버킷이 없을 때 churches/{churchId}/ 접두사 강제) */
  SHARED_STORAGE_JSON?: string;
}

export function getUnifiedPublicFirebaseConfig(
  env: WorkerEnv,
): UnifiedPublicFirebaseConfig | null {
  if (!env.UNIFIED_FIREBASE_PUBLIC_JSON) return null;
  try {
    const parsed = JSON.parse(env.UNIFIED_FIREBASE_PUBLIC_JSON) as Partial<UnifiedPublicFirebaseConfig>;
    if (parsed.apiKey && parsed.authDomain && parsed.projectId && parsed.appId) {
      return {
        apiKey: parsed.apiKey,
        authDomain: parsed.authDomain,
        projectId: parsed.projectId,
        appId: parsed.appId,
        storageBucket: parsed.storageBucket,
        messagingSenderId: parsed.messagingSenderId,
      };
    }
    return null;
  } catch {
    return null;
  }
}

export function getServiceAccountConfig(
  env: WorkerEnv,
): FirebaseServiceAccountConfig | null {
  if (!env.FIREBASE_SERVICE_ACCOUNT_JSON) return null;
  try {
    const parsed = JSON.parse(env.FIREBASE_SERVICE_ACCOUNT_JSON) as Partial<FirebaseServiceAccountConfig>;
    if (parsed.project_id && parsed.client_email && parsed.private_key) {
      return {
        project_id: parsed.project_id,
        client_email: parsed.client_email,
        private_key: parsed.private_key.replace(/\\n/g, "\n"),
      };
    }
    return null;
  } catch {
    return null;
  }
}

export function getUnifiedProjectId(env: WorkerEnv): string | null {
  return (
    getUnifiedPublicFirebaseConfig(env)?.projectId ??
    getServiceAccountConfig(env)?.project_id ??
    null
  );
}

export function getPublicTenant(
  env: WorkerEnv,
  churchId: string,
): ServerTenantPublicConfig | null {
  if (!env.TENANT_PUBLIC_JSON) return null;
  try {
    const parsed = JSON.parse(env.TENANT_PUBLIC_JSON) as
      | Record<string, ServerTenantPublicConfig>
      | ServerTenantPublicConfig[];
    if (Array.isArray(parsed)) {
      return parsed.find((t) => t.id === churchId) ?? null;
    }
    return parsed[churchId] ?? null;
  } catch {
    return null;
  }
}

export function getStorageTenant(
  env: WorkerEnv,
  churchId: string,
): ServerTenantStorageConfig | null {
  if (env.TENANT_STORAGE_JSON) {
    try {
      const parsed = JSON.parse(env.TENANT_STORAGE_JSON) as Record<
        string,
        ServerTenantStorageConfig
      >;
      if (parsed[churchId]) {
        return parsed[churchId];
      }
    } catch {
      // ignore malformed JSON
    }
  }

  if (env.SHARED_STORAGE_JSON) {
    try {
      const shared = JSON.parse(env.SHARED_STORAGE_JSON) as Partial<ServerTenantStorageConfig>;
      const unifiedProjectId = getUnifiedProjectId(env) ?? shared.firebaseProjectId;
      if (
        shared.provider &&
        shared.endpoint &&
        shared.region &&
        shared.bucket &&
        shared.accessKeyId &&
        shared.secretAccessKey &&
        unifiedProjectId
      ) {
        return {
          provider: shared.provider,
          endpoint: shared.endpoint,
          region: shared.region,
          bucket: shared.bucket,
          accessKeyId: shared.accessKeyId,
          secretAccessKey: shared.secretAccessKey,
          firebaseProjectId: unifiedProjectId,
          sharedBucket: true,
        };
      }
    } catch {
      // ignore malformed JSON
    }
  }

  return null;
}
