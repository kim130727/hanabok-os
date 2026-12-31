import {
  AuthError,
  authenticateRequest,
  getChurchAccess,
  hasChurchPermission,
  loadChurchRoles,
  VALID_CHURCH_ID_RE,
} from "../../_lib/authorization";
import { createFirestoreRestStore, type FirestoreStore } from "../../_lib/firestoreRest";
import { createS3PresignedUrl } from "../../_lib/s3Signer";
import {
  getStorageTenant,
  getUnifiedProjectId,
  type WorkerEnv,
} from "../../_lib/tenantConfig";
import type { VerifiedFirebaseToken } from "../../_lib/firebaseAuth";

export const MAX_PRESIGN_EXPIRY_SECONDS = 300;
const ALLOWED_KEY_PREFIXES = ["office/", "attachments/", "erp/", "members/"];

interface PagesContext {
  request: Request;
  env: WorkerEnv;
  /** 테스트용 의존성 주입 */
  store?: FirestoreStore | null;
  verifyToken?: (token: string, projectId: string) => Promise<VerifiedFirebaseToken>;
}

interface PresignRequestBody {
  churchId?: string;
  objectKey?: string;
  method?: "GET" | "PUT" | "DELETE";
  expiresInSeconds?: number;
  departmentId?: string;
}

export function sanitizeAndScopeObjectKey(
  rawKey: string,
  churchId: string,
  sharedBucket: boolean,
): string {
  const normalized = rawKey.trim().replace(/^\/+/, "");
  if (
    !normalized ||
    normalized.includes("..") ||
    normalized.includes("\\") ||
    /[\x00-\x1f\x7f]/.test(normalized)
  ) {
    throw new Error("허용되지 않은 파일 경로입니다.");
  }

  // 이미 다른 교회의 경로를 직접 지정하는 시도 차단
  if (normalized.startsWith("churches/")) {
    const expectedPrefix = `churches/${churchId}/`;
    if (!normalized.startsWith(expectedPrefix)) {
      throw new Error("다른 교회의 파일 경로에는 접근할 수 없습니다.");
    }
    const innerKey = normalized.slice(expectedPrefix.length);
    if (!ALLOWED_KEY_PREFIXES.some((p) => innerKey.startsWith(p))) {
      throw new Error("허용된 업무 폴더(office, attachments, erp, members) 외에는 접근할 수 없습니다.");
    }
    return sharedBucket ? normalized : innerKey;
  }

  if (!ALLOWED_KEY_PREFIXES.some((p) => normalized.startsWith(p))) {
    throw new Error("허용된 업무 폴더(office, attachments, erp, members) 외에는 접근할 수 없습니다.");
  }

  return sharedBucket ? `churches/${churchId}/${normalized}` : normalized;
}

export const onRequestPost = async (context: PagesContext): Promise<Response> => {
  let body: PresignRequestBody;
  try {
    body = (await context.request.json()) as PresignRequestBody;
  } catch {
    return Response.json({ error: "요청 본문이 올바른 JSON이 아닙니다." }, { status: 400 });
  }

  const churchId = String(body.churchId ?? "").trim().toLowerCase();
  if (!VALID_CHURCH_ID_RE.test(churchId)) {
    return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
  }

  const method = body.method ?? "GET";
  if (method !== "GET" && method !== "PUT" && method !== "DELETE") {
    return Response.json({ error: "허용되지 않은 HTTP 메서드입니다." }, { status: 400 });
  }

  const storageConfig = getStorageTenant(context.env, churchId);
  if (!storageConfig) {
    return Response.json(
      { error: "해당 교회의 비공개 파일 저장소가 아직 연결되지 않았습니다." },
      { status: 404 },
    );
  }

  const unifiedProjectId = getUnifiedProjectId(context.env);
  const expectedProjectId = unifiedProjectId ?? storageConfig.firebaseProjectId;

  // 1) Firebase ID Token 암호학적 검증
  let verified: VerifiedFirebaseToken;
  try {
    verified = await authenticateRequest(context.request, context.env, {
      expectedProjectId,
      verifyToken: context.verifyToken,
    });
  } catch (err) {
    if (err instanceof AuthError) {
      return Response.json({ error: err.message }, { status: err.status });
    }
    return Response.json({ error: "인증 토큰 검증에 실패했습니다." }, { status: 403 });
  }

  // 2) 통합형 또는 신뢰 Firestore 연결 시: 교회 소속·작업 권한 필수 검증
  //    (공용 프로젝트 토큰만으로는 다른 교회 파일에 절대 접근 불가)
  const store = context.store !== undefined ? context.store : createFirestoreRestStore(context.env);
  if (unifiedProjectId || storageConfig.sharedBucket || store) {
    if (!store) {
      return Response.json(
        { error: "신뢰 서버 권한 저장소가 구성되지 않아 파일 서명을 발급할 수 없습니다." },
        { status: 503 },
      );
    }

    const churchDoc = await store.getDoc(`churches/${churchId}`);
    if (churchDoc && churchDoc.data.status === "suspended") {
      return Response.json({ error: "이용이 중지된 교회입니다." }, { status: 403 });
    }

    const access = await getChurchAccess(store, churchId, verified.uid);
    if (!access?.active) {
      return Response.json(
        { error: "해당 교회의 활성 소속 권한이 없습니다." },
        { status: 403 },
      );
    }

    const rolesMap = await loadChurchRoles(store, churchId);
    const requiredPermission = method === "GET" ? "office.read" : "office.write";
    const allowed =
      hasChurchPermission(access, rolesMap, requiredPermission, body.departmentId ?? null) ||
      hasChurchPermission(access, rolesMap, "admin.manage");

    if (!allowed) {
      return Response.json(
        { error: "요청한 파일 작업에 대한 권한이 없습니다." },
        { status: 403 },
      );
    }
  }

  // 3) 서버가 허용된 파일 경로와 만료 상한을 결정
  let scopedKey: string;
  try {
    scopedKey = sanitizeAndScopeObjectKey(
      String(body.objectKey ?? ""),
      churchId,
      Boolean(storageConfig.sharedBucket),
    );
  } catch (err) {
    return Response.json(
      { error: err instanceof Error ? err.message : "유효하지 않은 파일 경로입니다." },
      { status: 400 },
    );
  }

  const requestedExpiry = Number(body.expiresInSeconds ?? MAX_PRESIGN_EXPIRY_SECONDS);
  const clampedExpiry = Math.max(
    30,
    Math.min(
      Number.isFinite(requestedExpiry) ? Math.floor(requestedExpiry) : MAX_PRESIGN_EXPIRY_SECONDS,
      MAX_PRESIGN_EXPIRY_SECONDS,
    ),
  );

  // 4) 교회별 또는 교회 접두사가 강제된 공용 버킷에 SigV4 Presigned URL 발급
  try {
    const signed = await createS3PresignedUrl({
      endpoint: storageConfig.endpoint,
      region: storageConfig.region,
      bucket: storageConfig.bucket,
      accessKeyId: storageConfig.accessKeyId,
      secretAccessKey: storageConfig.secretAccessKey,
      method,
      objectKey: scopedKey,
      expiresInSeconds: clampedExpiry,
    });

    return Response.json({
      ...signed,
      provider: storageConfig.provider,
      uid: verified.uid,
    });
  } catch (err) {
    return Response.json(
      { error: err instanceof Error ? err.message : "서명 URL 발급에 실패했습니다." },
      { status: 400 },
    );
  }
};
