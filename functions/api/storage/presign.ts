import { verifyFirebaseIdToken } from "../../_lib/firebaseAuth";
import { createS3PresignedUrl } from "../../_lib/s3Signer";
import { getStorageTenant, type WorkerEnv } from "../../_lib/tenantConfig";

interface PagesContext {
  request: Request;
  env: WorkerEnv;
}

interface PresignRequestBody {
  churchId?: string;
  objectKey?: string;
  method?: "GET" | "PUT" | "DELETE";
  expiresInSeconds?: number;
}

export const onRequestPost = async (context: PagesContext): Promise<Response> => {
  const authHeader = context.request.headers.get("Authorization") ?? "";
  if (!authHeader.startsWith("Bearer ")) {
    return Response.json({ error: "인증 토큰이 필요합니다." }, { status: 401 });
  }
  const idToken = authHeader.slice("Bearer ".length).trim();

  let body: PresignRequestBody;
  try {
    body = (await context.request.json()) as PresignRequestBody;
  } catch {
    return Response.json({ error: "요청 본문이 올바른 JSON이 아닙니다." }, { status: 400 });
  }

  const churchId = String(body.churchId ?? "").trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9-]{1,47}$/.test(churchId)) {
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

  // 1) 해당 교회의 독립 Firebase 프로젝트가 발급한 ID Token 암호학적 검증
  let verified;
  try {
    verified = await verifyFirebaseIdToken(idToken, storageConfig.firebaseProjectId);
  } catch (err) {
    return Response.json(
      { error: err instanceof Error ? err.message : "인증 토큰 검증에 실패했습니다." },
      { status: 403 },
    );
  }

  // 2) 교회별 비공개 버킷(Backblaze B2 / Cloudflare R2)에 대한 SigV4 Presigned URL 발급
  try {
    const signed = await createS3PresignedUrl({
      endpoint: storageConfig.endpoint,
      region: storageConfig.region,
      bucket: storageConfig.bucket,
      accessKeyId: storageConfig.accessKeyId,
      secretAccessKey: storageConfig.secretAccessKey,
      method,
      objectKey: String(body.objectKey ?? ""),
      expiresInSeconds: body.expiresInSeconds ?? 300,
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
