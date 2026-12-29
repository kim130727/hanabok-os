export interface S3PresignInput {
  /** S3 호환 엔드포인트 (예: https://s3.us-west-004.backblazeb2.com 또는 https://<acc>.r2.cloudflarestorage.com) */
  endpoint: string;
  /** 리전 (Backblaze B2: us-west-004 등, Cloudflare R2: auto) */
  region: string;
  /** 교회 전용 비공개 버킷명 */
  bucket: string;
  accessKeyId: string;
  secretAccessKey: string;
  /** HTTP 메서드 */
  method: "GET" | "PUT" | "DELETE";
  /** 버킷 내 객체 키 */
  objectKey: string;
  /** 유효 시간 (초, 기본 300초, 최대 3600초) */
  expiresInSeconds?: number;
  /** 테스트 가능성을 위한 기준 시각 */
  now?: Date;
}

const encoder = new TextEncoder();

function toHex(bytes: ArrayBuffer | Uint8Array): string {
  const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let out = "";
  for (let i = 0; i < arr.length; i++) {
    out += arr[i].toString(16).padStart(2, "0");
  }
  return out;
}

async function sha256Hex(input: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", encoder.encode(input));
  return toHex(digest);
}

async function hmacSha256(
  key: Uint8Array | ArrayBuffer,
  message: string,
): Promise<Uint8Array> {
  const cryptoKey = await crypto.subtle.importKey(
    "raw",
    key as BufferSource,
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"],
  );
  const sig = await crypto.subtle.sign("HMAC", cryptoKey, encoder.encode(message));
  return new Uint8Array(sig);
}

function encodeRfc3986(value: string): string {
  return encodeURIComponent(value).replace(
    /[!'()*]/g,
    (ch) => `%${ch.charCodeAt(0).toString(16).toUpperCase()}`,
  );
}

function encodeS3Path(path: string): string {
  return path
    .split("/")
    .map((segment) => encodeRfc3986(segment))
    .join("/");
}

/**
 * 경로 탐색 공격(`..`, 선행 슬래시, 제어문자)을 차단합니다.
 */
export function sanitizeObjectKey(rawKey: string): string {
  const trimmed = rawKey.trim().replace(/^\/+/, "");
  if (!trimmed || trimmed.length > 512) {
    throw new Error("유효하지 않은 파일 경로입니다.");
  }
  if (trimmed.includes("..") || trimmed.includes("\\") || /[\x00-\x1f]/.test(trimmed)) {
    throw new Error("허용되지 않은 문자가 포함된 파일 경로입니다.");
  }
  return trimmed;
}

function formatAmzDate(date: Date): { amzDate: string; dateStamp: string } {
  const iso = date.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}Z$/, "Z");
  return {
    amzDate: iso,
    dateStamp: iso.slice(0, 8),
  };
}

/**
 * AWS Signature Version 4 Presigned URL 생성기.
 * Backblaze B2 S3 호환 API와 Cloudflare R2 S3 API 모두 지원합니다.
 */
export async function createS3PresignedUrl(
  input: S3PresignInput,
): Promise<{ url: string; expiresAt: string; method: string; objectKey: string }> {
  const objectKey = sanitizeObjectKey(input.objectKey);
  const expires = Math.min(Math.max(Math.floor(input.expiresInSeconds ?? 300), 30), 3600);
  const now = input.now ?? new Date();
  const { amzDate, dateStamp } = formatAmzDate(now);

  const endpointUrl = new URL(input.endpoint);
  const host = endpointUrl.host;
  const canonicalUri = `/${encodeRfc3986(input.bucket)}/${encodeS3Path(objectKey)}`;
  const credentialScope = `${dateStamp}/${input.region}/s3/aws4_request`;

  const queryEntries: Array<[string, string]> = [
    ["X-Amz-Algorithm", "AWS4-HMAC-SHA256"],
    ["X-Amz-Credential", `${input.accessKeyId}/${credentialScope}`],
    ["X-Amz-Date", amzDate],
    ["X-Amz-Expires", String(expires)],
    ["X-Amz-SignedHeaders", "host"],
  ];

  queryEntries.sort((a, b) => a[0].localeCompare(b[0]));
  const canonicalQueryString = queryEntries
    .map(([k, v]) => `${encodeRfc3986(k)}=${encodeRfc3986(v)}`)
    .join("&");

  const canonicalHeaders = `host:${host}\n`;
  const signedHeaders = "host";
  const payloadHash = "UNSIGNED-PAYLOAD";

  const canonicalRequest = [
    input.method,
    canonicalUri,
    canonicalQueryString,
    canonicalHeaders,
    signedHeaders,
    payloadHash,
  ].join("\n");

  const stringToSign = [
    "AWS4-HMAC-SHA256",
    amzDate,
    credentialScope,
    await sha256Hex(canonicalRequest),
  ].join("\n");

  const kDate = await hmacSha256(encoder.encode(`AWS4${input.secretAccessKey}`), dateStamp);
  const kRegion = await hmacSha256(kDate, input.region);
  const kService = await hmacSha256(kRegion, "s3");
  const kSigning = await hmacSha256(kService, "aws4_request");
  const signature = toHex(await hmacSha256(kSigning, stringToSign));

  const signedUrl = `${endpointUrl.origin}${canonicalUri}?${canonicalQueryString}&X-Amz-Signature=${signature}`;
  const expiresAt = new Date(now.getTime() + expires * 1000).toISOString();

  return {
    url: signedUrl,
    expiresAt,
    method: input.method,
    objectKey,
  };
}
