/**
 * 하나복 로컬 워크스페이스 전용 클라이언트 암호화 모듈 (Web Crypto API)
 * - 데이터 암호화: 랜덤 256-bit DEK + AES-256-GCM (기밀성 + 무결성 검증)
 * - 키 래핑(이중 잠금):
 *   1) 사용자 비밀번호 (PBKDF2-SHA256)
 *   2) 20자리 복구 키 (HBK-XXXX-XXXX-XXXX-XXXX, PBKDF2-SHA256)
 * - 평문 비밀번호나 복구 키는 파일이나 서버 어디에도 저장되지 않습니다.
 */

export interface WrappedKeySlot {
  salt: string;
  iv: string;
  wrappedKey: string;
}

export interface EncryptedHanabokEnvelope {
  format: "hanabok-encrypted-workspace";
  version: 1;
  kdf: "PBKDF2-SHA256";
  iterations: number;
  cipher: "AES-256-GCM";
  payloadIv: string;
  ciphertext: string;
  slots: {
    password: WrappedKeySlot;
    recovery: WrappedKeySlot;
  };
}

const DEFAULT_PBKDF2_ITERATIONS = 200_000;
const RECOVERY_ALPHABET = "23456789ABCDEFGHJKLMNPQRSTUVWXYZ"; // 혼동 문자(0,O,1,I) 제외

function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

function base64ToBytes(b64: string): Uint8Array<ArrayBuffer> {
  const binary = atob(b64);
  const buffer = new ArrayBuffer(binary.length);
  const bytes = new Uint8Array(buffer);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function randomBytes(length: number): Uint8Array<ArrayBuffer> {
  const buffer = new ArrayBuffer(length);
  const bytes = new Uint8Array(buffer);
  crypto.getRandomValues(bytes);
  return bytes;
}

export function generateRecoveryKey(): string {
  const raw = randomBytes(16);
  const chars: string[] = [];
  for (let i = 0; i < 16; i++) {
    chars.push(RECOVERY_ALPHABET[raw[i] % RECOVERY_ALPHABET.length]);
  }
  return `HBK-${chars.slice(0, 4).join("")}-${chars.slice(4, 8).join("")}-${chars.slice(8, 12).join("")}-${chars.slice(12, 16).join("")}`;
}

async function deriveWrappingKey(
  secret: string,
  salt: Uint8Array<ArrayBuffer>,
  iterations: number,
): Promise<CryptoKey> {
  const keyMaterial = await crypto.subtle.importKey(
    "raw",
    new TextEncoder().encode(secret),
    "PBKDF2",
    false,
    ["deriveKey"],
  );
  return crypto.subtle.deriveKey(
    { name: "PBKDF2", salt, iterations, hash: "SHA-256" },
    keyMaterial,
    { name: "AES-GCM", length: 256 },
    false,
    ["wrapKey", "unwrapKey"],
  );
}

async function wrapDekWithSecret(
  dek: CryptoKey,
  secret: string,
  iterations: number,
): Promise<WrappedKeySlot> {
  const salt = randomBytes(16);
  const iv = randomBytes(12);
  const wrappingKey = await deriveWrappingKey(secret, salt, iterations);
  const wrapped = await crypto.subtle.wrapKey("raw", dek, wrappingKey, {
    name: "AES-GCM",
    iv,
  });
  return {
    salt: bytesToBase64(salt),
    iv: bytesToBase64(iv),
    wrappedKey: bytesToBase64(new Uint8Array(wrapped)),
  };
}

async function tryUnwrapDek(
  slot: WrappedKeySlot,
  secret: string,
  iterations: number,
): Promise<CryptoKey | null> {
  try {
    const salt = base64ToBytes(slot.salt);
    const iv = base64ToBytes(slot.iv);
    const wrapped = base64ToBytes(slot.wrappedKey);
    const wrappingKey = await deriveWrappingKey(secret, salt, iterations);
    return await crypto.subtle.unwrapKey(
      "raw",
      wrapped,
      wrappingKey,
      { name: "AES-GCM", iv },
      { name: "AES-GCM", length: 256 },
      false,
      ["decrypt"],
    );
  } catch {
    return null;
  }
}

export function isEncryptedHanabokFile(rawText: string): boolean {
  try {
    const parsed = JSON.parse(rawText) as Partial<EncryptedHanabokEnvelope>;
    return parsed?.format === "hanabok-encrypted-workspace" && parsed.version === 1;
  } catch {
    return false;
  }
}

/**
 * 평문 JSON 문자열을 AES-256-GCM으로 암호화하고,
 * 사용자 비밀번호와 복구 키 두 가지로 각각 래핑한 `.hanabok` 봉투를 생성합니다.
 */
export async function encryptLocalWorkspace(
  plaintextJson: string,
  password: string,
  options?: { recoveryKey?: string; iterations?: number },
): Promise<{ envelopeJson: string; recoveryKey: string }> {
  const cleanPassword = password.trim();
  if (cleanPassword.length < 6) {
    throw new Error("파일 비밀번호는 6자 이상으로 입력해 주세요.");
  }
  const iterations = options?.iterations ?? DEFAULT_PBKDF2_ITERATIONS;
  const recoveryKey = (options?.recoveryKey?.trim().toUpperCase() || generateRecoveryKey());

  const dek = await crypto.subtle.generateKey(
    { name: "AES-GCM", length: 256 },
    true,
    ["encrypt", "decrypt"],
  );

  const payloadIv = randomBytes(12);
  const cipherBuffer = await crypto.subtle.encrypt(
    { name: "AES-GCM", iv: payloadIv },
    dek,
    new TextEncoder().encode(plaintextJson),
  );

  const [passwordSlot, recoverySlot] = await Promise.all([
    wrapDekWithSecret(dek, cleanPassword, iterations),
    wrapDekWithSecret(dek, recoveryKey, iterations),
  ]);

  const envelope: EncryptedHanabokEnvelope = {
    format: "hanabok-encrypted-workspace",
    version: 1,
    kdf: "PBKDF2-SHA256",
    iterations,
    cipher: "AES-256-GCM",
    payloadIv: bytesToBase64(payloadIv),
    ciphertext: bytesToBase64(new Uint8Array(cipherBuffer)),
    slots: {
      password: passwordSlot,
      recovery: recoverySlot,
    },
  };

  return {
    envelopeJson: JSON.stringify(envelope),
    recoveryKey,
  };
}

/**
 * `.hanabok` 암호화 파일을 사용자 비밀번호 또는 복구 키로 복호화합니다.
 */
export async function decryptLocalWorkspace(
  envelopeJson: string,
  secret: string,
): Promise<{ plaintextJson: string; unlockedBy: "password" | "recovery" }> {
  const cleanSecret = secret.trim();
  if (!cleanSecret) {
    throw new Error("비밀번호 또는 복구 키를 입력해 주세요.");
  }

  let envelope: EncryptedHanabokEnvelope;
  try {
    envelope = JSON.parse(envelopeJson) as EncryptedHanabokEnvelope;
  } catch {
    throw new Error("암호화 파일 형식이 올바르지 않습니다.");
  }

  if (
    envelope.format !== "hanabok-encrypted-workspace" ||
    envelope.version !== 1 ||
    !envelope.slots?.password ||
    !envelope.slots?.recovery
  ) {
    throw new Error("지원하지 않는 하나복 암호화 파일 형식입니다.");
  }

  const iterations = Number(envelope.iterations) || DEFAULT_PBKDF2_ITERATIONS;
  let dek = await tryUnwrapDek(envelope.slots.password, cleanSecret, iterations);
  let unlockedBy: "password" | "recovery" = "password";

  if (!dek) {
    dek = await tryUnwrapDek(
      envelope.slots.recovery,
      cleanSecret.toUpperCase(),
      iterations,
    );
    unlockedBy = "recovery";
  }

  if (!dek) {
    throw new Error("비밀번호(또는 복구 키)가 올바르지 않거나 파일이 손상되었습니다.");
  }

  try {
    const plainBuffer = await crypto.subtle.decrypt(
      { name: "AES-GCM", iv: base64ToBytes(envelope.payloadIv) },
      dek,
      base64ToBytes(envelope.ciphertext),
    );
    return {
      plaintextJson: new TextDecoder().decode(plainBuffer),
      unlockedBy,
    };
  } catch {
    throw new Error("파일 무결성 검증에 실패했습니다. 파일이 변조되었거나 손상되었습니다.");
  }
}
