export interface VerifiedFirebaseToken {
  uid: string;
  email?: string;
  projectId: string;
  exp: number;
  iat: number;
}

interface JwtHeader {
  alg?: string;
  kid?: string;
  typ?: string;
}

interface JwtPayload {
  aud?: string;
  iss?: string;
  sub?: string;
  exp?: number;
  iat?: number;
  email?: string;
  [key: string]: unknown;
}

const GOOGLE_JWK_URL =
  "https://www.googleapis.com/service_accounts/v1/jwk/securetoken@system.gserviceaccount.com";

let cachedJwks: { keys: JsonWebKey[]; fetchedAt: number } | null = null;
const JWKS_TTL_MS = 1000 * 60 * 30;

function base64UrlToUint8Array(input: string): Uint8Array {
  const padded = input.replace(/-/g, "+").replace(/_/g, "/") + "=".repeat((4 - (input.length % 4)) % 4);
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function decodeJwtParts(token: string): {
  header: JwtHeader;
  payload: JwtPayload;
  signingInput: string;
  signature: Uint8Array;
} {
  const parts = token.split(".");
  if (parts.length !== 3) {
    throw new Error("올바르지 않은 JWT 형식입니다.");
  }
  const decoder = new TextDecoder();
  const header = JSON.parse(decoder.decode(base64UrlToUint8Array(parts[0]))) as JwtHeader;
  const payload = JSON.parse(decoder.decode(base64UrlToUint8Array(parts[1]))) as JwtPayload;
  const signature = base64UrlToUint8Array(parts[2]);
  return {
    header,
    payload,
    signingInput: `${parts[0]}.${parts[1]}`,
    signature,
  };
}

async function fetchGoogleJwks(): Promise<JsonWebKey[]> {
  if (cachedJwks && Date.now() - cachedJwks.fetchedAt < JWKS_TTL_MS) {
    return cachedJwks.keys;
  }
  const res = await fetch(GOOGLE_JWK_URL);
  if (!res.ok) {
    throw new Error("Firebase 공개키를 불러오지 못했습니다.");
  }
  const data = (await res.json()) as { keys?: JsonWebKey[] };
  const keys = data.keys ?? [];
  cachedJwks = { keys, fetchedAt: Date.now() };
  return keys;
}

/**
 * 특정 교회의 Firebase 프로젝트(expectedProjectId)가 발급한 ID Token을 검증합니다.
 */
export async function verifyFirebaseIdToken(
  token: string,
  expectedProjectId: string,
  options?: {
    jwks?: JsonWebKey[];
    nowSeconds?: number;
  },
): Promise<VerifiedFirebaseToken> {
  const { header, payload, signingInput, signature } = decodeJwtParts(token);
  const nowSec = options?.nowSeconds ?? Math.floor(Date.now() / 1000);

  if (header.alg !== "RS256" || !header.kid) {
    throw new Error("지원하지 않는 토큰 서명 알고리즘입니다.");
  }
  if (payload.aud !== expectedProjectId) {
    throw new Error("다른 교회의 Firebase 프로젝트에서 발급된 토큰입니다.");
  }
  if (payload.iss !== `https://securetoken.google.com/${expectedProjectId}`) {
    throw new Error("토큰 발급자(iss)가 교회 프로젝트와 일치하지 않습니다.");
  }
  if (!payload.sub || typeof payload.sub !== "string" || payload.sub.length > 128) {
    throw new Error("유효하지 않은 사용자 식별자(sub)입니다.");
  }
  if (typeof payload.exp !== "number" || payload.exp <= nowSec) {
    throw new Error("만료된 인증 토큰입니다.");
  }
  if (typeof payload.iat !== "number" || payload.iat > nowSec + 300) {
    throw new Error("발급 시각이 올바르지 않은 토큰입니다.");
  }

  const keys = options?.jwks ?? (await fetchGoogleJwks());
  const jwk = keys.find((k) => (k as JsonWebKey & { kid?: string }).kid === header.kid);
  if (!jwk) {
    throw new Error("토큰 서명 키(kid)를 찾을 수 없습니다.");
  }

  const publicKey = await crypto.subtle.importKey(
    "jwk",
    jwk,
    { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
    false,
    ["verify"],
  );

  const valid = await crypto.subtle.verify(
    "RSASSA-PKCS1-v1_5",
    publicKey,
    signature as BufferSource,
    new TextEncoder().encode(signingInput),
  );

  if (!valid) {
    throw new Error("토큰 서명 검증에 실패했습니다.");
  }

  return {
    uid: payload.sub,
    email: typeof payload.email === "string" ? payload.email : undefined,
    projectId: expectedProjectId,
    exp: payload.exp,
    iat: payload.iat,
  };
}
