import type {
  ChurchFirebaseConfig,
  ChurchTenantConfig,
  HanabokModuleId,
  TenantResolution,
  UnifiedRuntimeConfig,
} from "./types";

const LAST_CHURCH_KEY = "hanabok.os.lastChurchId";
const CUSTOM_TENANTS_KEY = "hanabok.os.customTenants.v1";

const RESERVED_SUBDOMAINS = new Set([
  "www",
  "app",
  "os",
  "api",
  "admin",
  "preview",
  "staging",
  "dev",
  "localhost",
]);

const VALID_CHURCH_ID_RE = /^[a-z0-9][a-z0-9-]{1,47}$/;

export function isValidChurchId(value: string | null | undefined): value is string {
  return typeof value === "string" && VALID_CHURCH_ID_RE.test(value);
}

export function normalizeModuleId(raw: string | null | undefined): HanabokModuleId | null {
  if (raw === "erp" || raw === "members" || raw === "office" || raw === "approvals") return raw;
  return null;
}

/**
 * URL(경로 /admin, /c/:churchId/:sub, 쿼리 ?church=, 서브도메인) 및 로컬 저장소에서
 * 현재 접속한 교회 ID, 활성 모듈, 관리자 경로 여부를 해석합니다.
 */
export function resolveTenantFromLocation(
  urlLike: { hostname: string; pathname: string; search: string },
  lastSavedChurchId?: string | null,
): TenantResolution {
  const pathSegments = urlLike.pathname.split("/").filter(Boolean);
  const params = new URLSearchParams(urlLike.search);

  // 0) 플랫폼 최고관리자 경로: /admin
  if (pathSegments[0] === "admin") {
    return {
      churchId: null,
      source: "none",
      moduleId: null,
      routeKind: "platform-admin",
    };
  }

  if (["login", "register", "welcome"].includes(pathSegments[0])) {
    return {
      churchId: null,
      source: "none",
      moduleId: normalizeModuleId(params.get("module")),
      routeKind:
        pathSegments[0] === "register"
          ? "register"
          : pathSegments[0] === "login"
            ? "login"
            : "portal",
    };
  }

  // 1) 경로: /c/{churchId}/{module|admin|approvals|settings|login?}
  if (pathSegments[0] === "c" && isValidChurchId(pathSegments[1])) {
    const sub = pathSegments[2];
    if (sub === "admin") {
      return {
        churchId: pathSegments[1],
        source: "path",
        moduleId: null,
        routeKind: "church-admin",
      };
    }
    if (sub === "approvals") {
      return {
        churchId: pathSegments[1],
        source: "path",
        moduleId: "approvals",
        routeKind: "module",
      };
    }
    if (sub === "settings") {
      return {
        churchId: pathSegments[1],
        source: "path",
        moduleId: null,
        routeKind: "settings",
      };
    }
    if (sub === "login") {
      return {
        churchId: pathSegments[1],
        source: "path",
        moduleId: normalizeModuleId(params.get("module")),
        routeKind: "login",
      };
    }
    const moduleId = normalizeModuleId(sub ?? params.get("module"));
    return {
      churchId: pathSegments[1],
      source: "path",
      moduleId,
      routeKind: moduleId ? "module" : "portal",
    };
  }

  // 2) 쿼리: ?church={churchId}&module={module?}
  const queryChurch = params.get("church")?.trim().toLowerCase();
  if (isValidChurchId(queryChurch)) {
    const moduleId = normalizeModuleId(params.get("module") ?? pathSegments[0]);
    return {
      churchId: queryChurch,
      source: "query",
      moduleId,
      routeKind: moduleId ? "module" : "portal",
    };
  }

  // 3) 서브도메인: {churchId}.hanabok.org (IP 주소나 localhost, pages.dev / workers.dev 기본 도메인 제외)
  const host = urlLike.hostname.toLowerCase();
  const hostParts = host.split(".");
  if (
    hostParts.length >= 3 &&
    !/^\d+\.\d+\.\d+\.\d+$/.test(host) &&
    !host.endsWith(".pages.dev") &&
    !host.endsWith(".workers.dev") &&
    !RESERVED_SUBDOMAINS.has(hostParts[0]) &&
    isValidChurchId(hostParts[0])
  ) {
    const sub = pathSegments[0];
    if (sub === "admin") {
      return { churchId: hostParts[0], source: "subdomain", moduleId: null, routeKind: "church-admin" };
    }
    if (sub === "approvals") {
      return { churchId: hostParts[0], source: "subdomain", moduleId: "approvals", routeKind: "module" };
    }
    const moduleId = normalizeModuleId(sub ?? params.get("module"));
    return {
      churchId: hostParts[0],
      source: "subdomain",
      moduleId,
      routeKind: moduleId ? "module" : "portal",
    };
  }

  // 4) 마지막 접속 교회
  if (isValidChurchId(lastSavedChurchId)) {
    const moduleId = normalizeModuleId(pathSegments[0] ?? params.get("module"));
    return {
      churchId: lastSavedChurchId,
      source: "storage",
      moduleId,
      routeKind: moduleId ? "module" : "portal",
    };
  }

  const moduleId = normalizeModuleId(pathSegments[0] ?? params.get("module"));
  return {
    churchId: null,
    source: "none",
    moduleId,
    routeKind: moduleId ? "module" : "portal",
  };
}

export const BUILTIN_TENANTS: ChurchTenantConfig[] = [
  {
    id: "saenuree3",
    name: "새누리3교회",
    subtitle: "서울 · 하나복 OS",
    homepageUrl: "https://saenuree3.org",
    accentColor: "#0f766e",
    storageProvider: "b2",
    firestoreLayout: "scoped",
    firebase: null,
  },
  {
    id: "local",
    name: "로컬 모드",
    subtitle: "무료 로컬 워크스페이스 · 내 PC 파일로 직접 열고 저장",
    accentColor: "#0369a1",
    storageProvider: "local",
    firestoreLayout: "root",
    firebase: null,
    isDemo: true,
  },
  {
    id: "demo",
    name: "로컬 모드",
    subtitle: "무료 로컬 워크스페이스 · 내 PC 파일로 직접 열고 저장",
    accentColor: "#0369a1",
    storageProvider: "local",
    firestoreLayout: "root",
    firebase: null,
    isDemo: true,
  },
];

/**
 * 빌드 환경변수에서 통합형 공용 Firebase 웹 설정을 읽습니다.
 * - `VITE_HANABOK_FIREBASE_JSON` 또는 개별 `VITE_FIREBASE_*` 변수 지원
 */
export function getEnvUnifiedFirebaseConfig(): ChurchFirebaseConfig | null {
  if (typeof import.meta === "undefined" || !import.meta.env) return null;

  const rawJson = import.meta.env.VITE_HANABOK_FIREBASE_JSON as string | undefined;
  if (rawJson) {
    try {
      const parsed = JSON.parse(rawJson) as Partial<ChurchFirebaseConfig>;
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
    } catch {
      // 잘못된 JSON은 무시하고 폴백 확인
    }
  }

  const apiKey = import.meta.env.VITE_FIREBASE_API_KEY as string | undefined;
  const authDomain = import.meta.env.VITE_FIREBASE_AUTH_DOMAIN as string | undefined;
  const projectId = import.meta.env.VITE_FIREBASE_PROJECT_ID as string | undefined;
  const appId = import.meta.env.VITE_FIREBASE_APP_ID as string | undefined;
  if (apiKey && authDomain && projectId && appId) {
    return {
      apiKey,
      authDomain,
      projectId,
      appId,
      storageBucket: import.meta.env.VITE_FIREBASE_STORAGE_BUCKET as string | undefined,
      messagingSenderId: import.meta.env.VITE_FIREBASE_MESSAGING_SENDER_ID as string | undefined,
    };
  }
  return null;
}

function parseEnvTenants(): ChurchTenantConfig[] {
  const raw =
    typeof import.meta !== "undefined" && import.meta.env
      ? (import.meta.env.VITE_HANABOK_TENANTS_JSON as string | undefined)
      : undefined;
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter((item) => item && isValidChurchId(item.id) && typeof item.name === "string");
  } catch {
    return [];
  }
}

export function loadCustomTenants(): ChurchTenantConfig[] {
  if (typeof window === "undefined") return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_TENANTS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter((item) => item && isValidChurchId(item.id) && typeof item.name === "string");
  } catch {
    return [];
  }
}

export function saveCustomTenant(tenant: ChurchTenantConfig): ChurchTenantConfig[] {
  const existing = loadCustomTenants().filter((t) => t.id !== tenant.id);
  const next = [...existing, tenant];
  if (typeof window !== "undefined") {
    window.localStorage.setItem(CUSTOM_TENANTS_KEY, JSON.stringify(next));
  }
  return next;
}

export function removeCustomTenant(churchId: string): ChurchTenantConfig[] {
  const next = loadCustomTenants().filter((t) => t.id !== churchId);
  if (typeof window !== "undefined") {
    window.localStorage.setItem(CUSTOM_TENANTS_KEY, JSON.stringify(next));
  }
  return next;
}

export function getSavedLastChurchId(): string | null {
  if (typeof window === "undefined") return null;
  const id = window.localStorage.getItem(LAST_CHURCH_KEY);
  return isValidChurchId(id) ? id : null;
}

export function setSavedLastChurchId(churchId: string | null): void {
  if (typeof window === "undefined") return;
  if (churchId && isValidChurchId(churchId)) {
    window.localStorage.setItem(LAST_CHURCH_KEY, churchId);
  } else {
    window.localStorage.removeItem(LAST_CHURCH_KEY);
  }
}

/**
 * 내장 레지스트리 + 빌드 환경변수 + 사용자 로컬 등록 교회를 병합합니다.
 * 우선순위: 로컬 커스텀 > 환경변수 > 내장 기본값
 */
export function listKnownTenants(): ChurchTenantConfig[] {
  const map = new Map<string, ChurchTenantConfig>();
  for (const t of BUILTIN_TENANTS) map.set(t.id, t);
  for (const t of parseEnvTenants()) map.set(t.id, { ...map.get(t.id), ...t });
  for (const t of loadCustomTenants()) map.set(t.id, { ...map.get(t.id), ...t });
  return Array.from(map.values());
}

/**
 * 서버 API(/api/config)에서 통합형 공용 Firebase 공개 설정을 조회합니다.
 */
export async function fetchUnifiedRuntimeConfig(): Promise<UnifiedRuntimeConfig | null> {
  try {
    const res = await fetch("/api/config", {
      headers: { Accept: "application/json" },
      signal: AbortSignal.timeout(8000),
    });
    if (!res.ok) return null;
    const data = (await res.json()) as Partial<UnifiedRuntimeConfig>;
    if (data.mode === "unified" && data.firebase?.apiKey && data.firebase?.projectId) {
      return { mode: "unified", firebase: data.firebase };
    }
    return { mode: "standalone", firebase: null };
  } catch {
    return null;
  }
}

/**
 * 서버 API(/api/tenants/:churchId)에서 런타임 공개 테넌트 설정을 조회합니다.
 * 로컬 개발 환경이나 미등록 교회일 경우 null을 반환합니다.
 */
export async function fetchRemoteTenantConfig(
  churchId: string,
): Promise<ChurchTenantConfig | null> {
  if (!isValidChurchId(churchId)) return null;
  try {
    const res = await fetch(`/api/tenants/${encodeURIComponent(churchId)}`, {
      headers: { Accept: "application/json" },
      signal: AbortSignal.timeout(8000),
    });
    if (!res.ok) return null;
    const data = (await res.json()) as { tenant?: ChurchTenantConfig };
    if (data.tenant?.id === churchId) {
      return data.tenant;
    }
    return null;
  } catch {
    return null;
  }
}
