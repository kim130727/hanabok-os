import { createFirestoreRestStore } from "../../_lib/firestoreRest";
import {
  getPublicTenant,
  getUnifiedPublicFirebaseConfig,
  type WorkerEnv,
} from "../../_lib/tenantConfig";

interface PagesContext {
  params: { churchId?: string };
  env: WorkerEnv;
}

export const onRequestGet = async (context: PagesContext): Promise<Response> => {
  const churchId = String(context.params.churchId ?? "").trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9-]{1,47}$/.test(churchId)) {
    return Response.json({ error: "유효하지 않은 교회 식별자입니다." }, { status: 400 });
  }

  // 1) 정적/환경변수 레지스트리 조회
  const tenant = getPublicTenant(context.env, churchId);
  if (tenant) {
    return Response.json(
      { tenant },
      {
        headers: {
          "Cache-Control": "public, max-age=60",
        },
      },
    );
  }

  // 2) 통합형 Firestore `churches/{churchId}` 조회 (비공개 업무 데이터 제외, 공개 메타만 반환)
  const store = createFirestoreRestStore(context.env);
  if (store) {
    try {
      const doc = await store.getDoc(`churches/${churchId}`);
      if (doc && doc.data.status === "active") {
        const unifiedFirebase = getUnifiedPublicFirebaseConfig(context.env);
        return Response.json(
          {
            tenant: {
              id: churchId,
              name: String(doc.data.name ?? churchId),
              subtitle: typeof doc.data.subtitle === "string" ? doc.data.subtitle : undefined,
              storageProvider: doc.data.storageProvider === "b2" ? "b2" : "r2",
              mode: "unified",
              status: "active",
              schemaVersion: Number(doc.data.schemaVersion ?? 1),
              firestoreLayout: "scoped",
              firebase: unifiedFirebase,
            },
          },
          {
            headers: {
              "Cache-Control": "public, max-age=60",
            },
          },
        );
      }
    } catch {
      // Firestore 조회 오류 시 404 반환
    }
  }

  return Response.json({ error: "등록되지 않은 교회입니다." }, { status: 404 });
};
