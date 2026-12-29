import type { ChurchTenantConfig, HanabokModuleId, TenantResolution } from "./types";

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
  if (raw === "erp" || raw === "members" || raw === "office") return raw;
  return null;
}

/**
 * URL(경로 /c/:churchId, 쿼리 ?church=, 서브도메인) 및 로컬 저장소에서
 * 현재 접속한 교회 ID와 활성 모듈을 해석합니다.
 */
export function resolveTenantFromLocation(
  urlLike: { hostname: string; pathname: string; search: string },
  lastSavedChurchId?: string | null,
): TenantResolution {
  const pathSegments = urlLike.pathname.split("/").filter(Boolean);
  const params = new URLSearchParams(urlLike.search);

  if (["login", "register", "welcome"].includes(pathSegments[0])) {
    return { churchId: null, source: "none", moduleId: normalizeModuleId(params.get("module")) };
  }

  // 1) 경로: /c/{churchId}/{module?}
  if (pathSegments[0] === "c" && isValidChurchId(pathSegments[1])) {
    return {
      churchId: pathSegments[1],
      source: "path",
      moduleId: normalizeModuleId(pathSegments[2] ?? params.get("module")),
    };
  }

  // 2) 쿼리: ?church={churchId}&module={module?}
  const queryChurch = params.get("church")?.trim().toLowerCase();
  if (isValidChurchId(queryChurch)) {
    return {
      churchId: queryChurch,
      source: "query",
      moduleId: normalizeModuleId(params.get("module") ?? pathSegments[0]),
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
    return {
      churchId: hostParts[0],
      source: "subdomain",
      moduleId: normalizeModuleId(pathSegments[0] ?? params.get("module")),
    };
  }

  // 4) 마지막 접속 교회
  if (isValidChurchId(lastSavedChurchId)) {
    return {
      churchId: lastSavedChurchId,
      source: "storage",
      moduleId: normalizeModuleId(pathSegments[0] ?? params.get("module")),
    };
  }

  return {
    churchId: null,
    source: "none",
    moduleId: normalizeModuleId(pathSegments[0] ?? params.get("module")),
  };
}

export const BUILTIN_TENANTS: ChurchTenantConfig[] = [
  {
    id: "saenuree3",
    name: "새누리3교회",
    subtitle: "서울 · 독립 Firebase + Backblaze B2",
    homepageUrl: "https://saenuree3.org",
    accentColor: "#0f766e",
    storageProvider: "b2",
    firestoreLayout: "scoped",
    firebase: null,
  },
  {
    id: "demo",
    name: "하나복 체험 교회",
    subtitle: "로컬 샌드박스 · 로그인 없이 기능 체험",
    accentColor: "#2563eb",
    storageProvider: "local",
    firestoreLayout: "root",
    firebase: null,
    isDemo: true,
  },
];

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
