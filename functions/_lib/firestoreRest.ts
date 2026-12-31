import {
  getServiceAccountConfig,
  getUnifiedProjectId,
  type FirebaseServiceAccountConfig,
  type WorkerEnv,
} from "./tenantConfig";

export type FirestoreData = Record<string, unknown>;

export interface FirestoreDocRecord {
  id: string;
  path: string;
  data: FirestoreData;
}

export interface FirestoreWriteOp {
  type: "set" | "create" | "delete";
  path: string;
  data?: FirestoreData;
}

export interface FirestoreStore {
  getDoc(path: string): Promise<FirestoreDocRecord | null>;
  listDocs(collectionPath: string): Promise<FirestoreDocRecord[]>;
  setDoc(path: string, data: FirestoreData): Promise<void>;
  /** 문서가 존재하지 않을 때만 원자적으로 생성합니다. 이미 존재하면 false를 반환합니다. */
  createDocIfAbsent(path: string, data: FirestoreData): Promise<boolean>;
  deleteDoc(path: string): Promise<void>;
  commitWrites(writes: FirestoreWriteOp[]): Promise<void>;
}

interface FirestoreValue {
  nullValue?: null;
  booleanValue?: boolean;
  integerValue?: string;
  doubleValue?: number;
  stringValue?: string;
  arrayValue?: { values?: FirestoreValue[] };
  mapValue?: { fields?: Record<string, FirestoreValue> };
  timestampValue?: string;
}

export function encodeFirestoreValue(value: unknown): FirestoreValue {
  if (value === null || value === undefined) return { nullValue: null };
  if (typeof value === "boolean") return { booleanValue: value };
  if (typeof value === "number") {
    if (Number.isInteger(value) && Number.isSafeInteger(value)) {
      return { integerValue: String(value) };
    }
    return { doubleValue: value };
  }
  if (typeof value === "string") return { stringValue: value };
  if (Array.isArray(value)) {
    return {
      arrayValue: {
        values: value.map((item) => encodeFirestoreValue(item)),
      },
    };
  }
  if (typeof value === "object") {
    const fields: Record<string, FirestoreValue> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        fields[k] = encodeFirestoreValue(v);
      }
    }
    return { mapValue: { fields } };
  }
  return { stringValue: String(value) };
}

export function decodeFirestoreValue(val: FirestoreValue | undefined): unknown {
  if (!val) return null;
  if ("nullValue" in val) return null;
  if ("booleanValue" in val) return Boolean(val.booleanValue);
  if ("integerValue" in val) return Number(val.integerValue);
  if ("doubleValue" in val) return Number(val.doubleValue);
  if ("stringValue" in val) return val.stringValue ?? "";
  if ("timestampValue" in val) return val.timestampValue ?? "";
  if ("arrayValue" in val) {
    return (val.arrayValue?.values ?? []).map((v) => decodeFirestoreValue(v));
  }
  if ("mapValue" in val) {
    const out: FirestoreData = {};
    for (const [k, v] of Object.entries(val.mapValue?.fields ?? {})) {
      out[k] = decodeFirestoreValue(v);
    }
    return out;
  }
  return null;
}

export function encodeFirestoreFields(data: FirestoreData): Record<string, FirestoreValue> {
  const fields: Record<string, FirestoreValue> = {};
  for (const [k, v] of Object.entries(data)) {
    if (v !== undefined) {
      fields[k] = encodeFirestoreValue(v);
    }
  }
  return fields;
}

export function decodeFirestoreFields(
  fields?: Record<string, FirestoreValue>,
): FirestoreData {
  const out: FirestoreData = {};
  if (!fields) return out;
  for (const [k, v] of Object.entries(fields)) {
    out[k] = decodeFirestoreValue(v);
  }
  return out;
}

function base64UrlEncodeBytes(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function base64UrlEncodeString(input: string): string {
  return base64UrlEncodeBytes(new TextEncoder().encode(input));
}

function pemToArrayBuffer(pem: string): ArrayBuffer {
  const cleaned = pem
    .replace(/-----BEGIN PRIVATE KEY-----/g, "")
    .replace(/-----END PRIVATE KEY-----/g, "")
    .replace(/\s+/g, "");
  const binary = atob(cleaned);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

let cachedAccessToken: { key: string; token: string; expiresAtMs: number } | null = null;

async function getGoogleAccessToken(sa: FirebaseServiceAccountConfig): Promise<string> {
  const cacheKey = `${sa.project_id}:${sa.client_email}`;
  if (cachedAccessToken && cachedAccessToken.key === cacheKey && cachedAccessToken.expiresAtMs > Date.now() + 60_000) {
    return cachedAccessToken.token;
  }

  const now = Math.floor(Date.now() / 1000);
  const header = base64UrlEncodeString(JSON.stringify({ alg: "RS256", typ: "JWT" }));
  const claim = base64UrlEncodeString(
    JSON.stringify({
      iss: sa.client_email,
      scope: "https://www.googleapis.com/auth/datastore",
      aud: "https://oauth2.googleapis.com/token",
      iat: now,
      exp: now + 3600,
    }),
  );
  const signingInput = `${header}.${claim}`;

  const cryptoKey = await crypto.subtle.importKey(
    "pkcs8",
    pemToArrayBuffer(sa.private_key),
    { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
    false,
    ["sign"],
  );
  const sigBuffer = await crypto.subtle.sign(
    "RSASSA-PKCS1-v1_5",
    cryptoKey,
    new TextEncoder().encode(signingInput),
  );
  const assertion = `${signingInput}.${base64UrlEncodeBytes(new Uint8Array(sigBuffer))}`;

  const res = await fetch("https://oauth2.googleapis.com/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
      assertion,
    }),
  });
  if (!res.ok) {
    throw new Error(`Google OAuth 토큰 발급 실패 (HTTP ${res.status})`);
  }
  const json = (await res.json()) as { access_token?: string; expires_in?: number };
  if (!json.access_token) {
    throw new Error("Google OAuth 응답에 access_token이 없습니다.");
  }
  cachedAccessToken = {
    key: cacheKey,
    token: json.access_token,
    expiresAtMs: Date.now() + (json.expires_in ?? 3600) * 1000,
  };
  return json.access_token;
}

function normalizePath(path: string): string {
  return path.replace(/^\/+|\/+$/g, "");
}

function docIdFromPath(path: string): string {
  const parts = normalizePath(path).split("/");
  return parts[parts.length - 1] ?? "";
}

/**
 * Cloudflare Workers에서 사용하는 Firestore REST API 클라이언트.
 * - 운영: Google 서비스 계정 JWT -> OAuth2 토큰
 * - 로컬: FIRESTORE_EMULATOR_HOST 설정 시 에뮬레이터(`Bearer owner`) 사용
 */
export function createFirestoreRestStore(env: WorkerEnv): FirestoreStore | null {
  const emulatorHost = env.FIRESTORE_EMULATOR_HOST?.trim();
  const sa = getServiceAccountConfig(env);
  const projectId = sa?.project_id ?? getUnifiedProjectId(env);

  if (!projectId || (!emulatorHost && !sa)) {
    return null;
  }

  const baseOrigin = emulatorHost
    ? emulatorHost.startsWith("http")
      ? emulatorHost.replace(/\/+$/, "")
      : `http://${emulatorHost.replace(/\/+$/, "")}`
    : "https://firestore.googleapis.com";

  const databasePath = `projects/${projectId}/databases/(default)`;
  const documentsBase = `${baseOrigin}/v1/${databasePath}/documents`;

  async function authHeaders(): Promise<Record<string, string>> {
    if (emulatorHost) {
      return { Authorization: "Bearer owner" };
    }
    const token = await getGoogleAccessToken(sa!);
    return { Authorization: `Bearer ${token}` };
  }

  return {
    async getDoc(path: string): Promise<FirestoreDocRecord | null> {
      const norm = normalizePath(path);
      const res = await fetch(`${documentsBase}/${norm}`, {
        headers: await authHeaders(),
      });
      if (res.status === 404) return null;
      if (!res.ok) {
        throw new Error(`Firestore getDoc 실패 (${norm}, HTTP ${res.status})`);
      }
      const json = (await res.json()) as {
        name?: string;
        fields?: Record<string, FirestoreValue>;
      };
      return {
        id: docIdFromPath(norm),
        path: norm,
        data: decodeFirestoreFields(json.fields),
      };
    },

    async listDocs(collectionPath: string): Promise<FirestoreDocRecord[]> {
      const norm = normalizePath(collectionPath);
      const records: FirestoreDocRecord[] = [];
      let pageToken = "";
      do {
        const url = new URL(`${documentsBase}/${norm}`);
        url.searchParams.set("pageSize", "200");
        if (pageToken) url.searchParams.set("pageToken", pageToken);
        const res = await fetch(url.toString(), {
          headers: await authHeaders(),
        });
        if (res.status === 404) return [];
        if (!res.ok) {
          throw new Error(`Firestore listDocs 실패 (${norm}, HTTP ${res.status})`);
        }
        const json = (await res.json()) as {
          documents?: Array<{ name: string; fields?: Record<string, FirestoreValue> }>;
          nextPageToken?: string;
        };
        for (const d of json.documents ?? []) {
          const marker = `/documents/`;
          const idx = d.name.indexOf(marker);
          const relPath = idx >= 0 ? d.name.slice(idx + marker.length) : d.name;
          records.push({
            id: docIdFromPath(relPath),
            path: relPath,
            data: decodeFirestoreFields(d.fields),
          });
        }
        pageToken = json.nextPageToken ?? "";
      } while (pageToken);
      return records;
    },

    async setDoc(path: string, data: FirestoreData): Promise<void> {
      const norm = normalizePath(path);
      const res = await fetch(`${documentsBase}/${norm}`, {
        method: "PATCH",
        headers: {
          ...(await authHeaders()),
          "Content-Type": "application/json",
        },
        body: JSON.stringify({ fields: encodeFirestoreFields(data) }),
      });
      if (!res.ok) {
        throw new Error(`Firestore setDoc 실패 (${norm}, HTTP ${res.status})`);
      }
    },

    async createDocIfAbsent(path: string, data: FirestoreData): Promise<boolean> {
      const norm = normalizePath(path);
      const url = new URL(`${documentsBase}/${norm}`);
      url.searchParams.set("currentDocument.exists", "false");
      const res = await fetch(url.toString(), {
        method: "PATCH",
        headers: {
          ...(await authHeaders()),
          "Content-Type": "application/json",
        },
        body: JSON.stringify({ fields: encodeFirestoreFields(data) }),
      });
      if (res.status === 409 || res.status === 400) {
        return false;
      }
      if (!res.ok) {
        throw new Error(`Firestore createDocIfAbsent 실패 (${norm}, HTTP ${res.status})`);
      }
      return true;
    },

    async deleteDoc(path: string): Promise<void> {
      const norm = normalizePath(path);
      const res = await fetch(`${documentsBase}/${norm}`, {
        method: "DELETE",
        headers: await authHeaders(),
      });
      if (res.status === 404) return;
      if (!res.ok) {
        throw new Error(`Firestore deleteDoc 실패 (${norm}, HTTP ${res.status})`);
      }
    },

    async commitWrites(writes: FirestoreWriteOp[]): Promise<void> {
      if (writes.length === 0) return;
      const body = {
        writes: writes.map((w) => {
          const fullName = `${databasePath}/documents/${normalizePath(w.path)}`;
          if (w.type === "delete") {
            return { delete: fullName };
          }
          const writeObj: Record<string, unknown> = {
            update: {
              name: fullName,
              fields: encodeFirestoreFields(w.data ?? {}),
            },
          };
          if (w.type === "create") {
            writeObj.currentDocument = { exists: false };
          }
          return writeObj;
        }),
      };
      const res = await fetch(`${baseOrigin}/v1/${databasePath}/documents:commit`, {
        method: "POST",
        headers: {
          ...(await authHeaders()),
          "Content-Type": "application/json",
        },
        body: JSON.stringify(body),
      });
      if (!res.ok) {
        throw new Error(`Firestore commitWrites 실패 (HTTP ${res.status})`);
      }
    },
  };
}

/**
 * 테스트 및 단위 검증용 인메모리 FirestoreStore.
 * `createDocIfAbsent`의 원자성과 `commitWrites`의 일괄 반영을 동일하게 보장합니다.
 */
export class MemoryFirestoreStore implements FirestoreStore {
  private readonly docs = new Map<string, FirestoreData>();

  private clone(data: FirestoreData): FirestoreData {
    return JSON.parse(JSON.stringify(data)) as FirestoreData;
  }

  async getDoc(path: string): Promise<FirestoreDocRecord | null> {
    const norm = normalizePath(path);
    const found = this.docs.get(norm);
    if (!found) return null;
    return { id: docIdFromPath(norm), path: norm, data: this.clone(found) };
  }

  async listDocs(collectionPath: string): Promise<FirestoreDocRecord[]> {
    const prefix = `${normalizePath(collectionPath)}/`;
    const results: FirestoreDocRecord[] = [];
    for (const [k, v] of this.docs.entries()) {
      if (!k.startsWith(prefix)) continue;
      const rest = k.slice(prefix.length);
      if (rest.includes("/")) continue; // 직계 하위 문서만 반환
      results.push({ id: rest, path: k, data: this.clone(v) });
    }
    return results;
  }

  async setDoc(path: string, data: FirestoreData): Promise<void> {
    this.docs.set(normalizePath(path), this.clone(data));
  }

  async createDocIfAbsent(path: string, data: FirestoreData): Promise<boolean> {
    const norm = normalizePath(path);
    if (this.docs.has(norm)) return false;
    this.docs.set(norm, this.clone(data));
    return true;
  }

  async deleteDoc(path: string): Promise<void> {
    this.docs.delete(normalizePath(path));
  }

  async commitWrites(writes: FirestoreWriteOp[]): Promise<void> {
    // 선행 조건 검사
    for (const w of writes) {
      const norm = normalizePath(w.path);
      if (w.type === "create" && this.docs.has(norm)) {
        throw new Error(`이미 존재하는 문서입니다: ${norm}`);
      }
    }
    for (const w of writes) {
      const norm = normalizePath(w.path);
      if (w.type === "delete") {
        this.docs.delete(norm);
      } else {
        this.docs.set(norm, this.clone(w.data ?? {}));
      }
    }
  }
}
