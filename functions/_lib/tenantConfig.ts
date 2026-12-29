export interface ServerTenantStorageConfig {
  provider: "b2" | "r2";
  endpoint: string;
  region: string;
  bucket: string;
  accessKeyId: string;
  secretAccessKey: string;
  firebaseProjectId: string;
}

export interface ServerTenantPublicConfig {
  id: string;
  name: string;
  subtitle?: string;
  homepageUrl?: string;
  accentColor?: string;
  storageProvider: "b2" | "r2" | "local";
  firestoreLayout?: "root" | "scoped";
  firebase: {
    apiKey: string;
    authDomain: string;
    projectId: string;
    appId: string;
  } | null;
}

export interface WorkerEnv {
  TENANT_PUBLIC_JSON?: string;
  TENANT_STORAGE_JSON?: string;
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
  if (!env.TENANT_STORAGE_JSON) return null;
  try {
    const parsed = JSON.parse(env.TENANT_STORAGE_JSON) as Record<
      string,
      ServerTenantStorageConfig
    >;
    return parsed[churchId] ?? null;
  } catch {
    return null;
  }
}
