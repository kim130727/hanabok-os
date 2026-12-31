import {
  AuthError,
  authenticateRequest,
  DEFAULT_DEPARTMENTS_TEMPLATE,
  DEFAULT_ROLES_TEMPLATE,
  getPlatformAdmin,
  VALID_CHURCH_ID_RE,
} from "../../_lib/authorization";
import type { VerifiedFirebaseToken } from "../../_lib/firebaseAuth";
import { createFirestoreRestStore, type FirestoreStore } from "../../_lib/firestoreRest";
import type { WorkerEnv } from "../../_lib/tenantConfig";

export interface PlatformApiContext {
  request: Request;
  env: WorkerEnv;
  store?: FirestoreStore | null;
  verifyToken?: (token: string, projectId: string) => Promise<VerifiedFirebaseToken>;
}

function getStore(ctx: PlatformApiContext): FirestoreStore {
  const store = ctx.store !== undefined ? ctx.store : createFirestoreRestStore(ctx.env);
  if (!store) {
    throw new AuthError(503, "신뢰 서버 Firestore 연결이 구성되지 않았습니다.");
  }
  return store;
}

function randomCode(prefix: string): string {
  const bytes = new Uint8Array(12);
  crypto.getRandomValues(bytes);
  const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
  return `${prefix}-${hex}`;
}

function errorResponse(err: unknown): Response {
  if (err instanceof AuthError) {
    return Response.json({ error: err.message }, { status: err.status });
  }
  return Response.json(
    { error: err instanceof Error ? err.message : "요청 처리 중 오류가 발생했습니다." },
    { status: 500 },
  );
}

/**
 * POST /api/admin/bootstrap
 * 최초 최고관리자 1회 지정 (신뢰 서버 시크릿 필수, 이미 운영자가 존재하면 거부).
 */
export async function handleBootstrapAdmin(ctx: PlatformApiContext): Promise<Response> {
  try {
    const store = getStore(ctx);
    const verified = await authenticateRequest(ctx.request, ctx.env, {
      verifyToken: ctx.verifyToken,
    });

    const expectedSecret = ctx.env.BOOTSTRAP_ADMIN_SECRET?.trim();
    if (!expectedSecret) {
      return Response.json(
        { error: "최초 관리자 부트스트랩이 비활성화되어 있습니다." },
        { status: 403 },
      );
    }

    const body = (await ctx.request.json().catch(() => ({}))) as {
      secret?: string;
      displayName?: string;
    };
    if (!body.secret || body.secret !== expectedSecret) {
      return Response.json({ error: "부트스트랩 시크릿이 일치하지 않습니다." }, { status: 403 });
    }

    const existingAdmins = await store.listDocs("platformAdmins");
    if (existingAdmins.some((d) => d.data.active === true)) {
      return Response.json(
        { error: "이미 활성 최고관리자가 등록되어 있습니다." },
        { status: 409 },
      );
    }

    const now = new Date().toISOString();
    const record = {
      uid: verified.uid,
      email: verified.email ?? "",
      displayName: body.displayName?.trim() || verified.email || "하나복 최고관리자",
      level: "SUPER_ADMIN",
      active: true,
      createdAt: now,
    };

    const created = await store.createDocIfAbsent(`platformAdmins/${verified.uid}`, record);
    if (!created) {
      return Response.json({ error: "이미 등록된 운영자입니다." }, { status: 409 });
    }

    await store.setDoc(`platformAuditLogs/${randomCode("plog")}`, {
      action: "BOOTSTRAP_PLATFORM_ADMIN",
      actorUid: verified.uid,
      targetUid: verified.uid,
      after: record,
      reason: "최초 하나복 최고관리자 지정",
      createdAt: now,
    });

    return Response.json({ admin: record }, { status: 201 });
  } catch (err) {
    return errorResponse(err);
  }
}

async function requirePlatformAdmin(ctx: PlatformApiContext) {
  const store = getStore(ctx);
  const verified = await authenticateRequest(ctx.request, ctx.env, {
    verifyToken: ctx.verifyToken,
  });
  const admin = await getPlatformAdmin(store, verified.uid);
  if (!admin?.active) {
    throw new AuthError(403, "하나복 최고관리자 권한이 필요합니다.");
  }
  return { store, verified, admin };
}

/**
 * GET /api/admin/churches
 */
export async function handleListChurches(ctx: PlatformApiContext): Promise<Response> {
  try {
    const { store } = await requirePlatformAdmin(ctx);
    const docs = await store.listDocs("churches");
    const churches = docs
      .map((d) => ({
        id: d.id,
        name: String(d.data.name ?? d.id),
        subtitle: typeof d.data.subtitle === "string" ? d.data.subtitle : "",
        status: String(d.data.status ?? "active"),
        schemaVersion: Number(d.data.schemaVersion ?? 1),
        storageProvider: String(d.data.storageProvider ?? "r2"),
        createdAt: String(d.data.createdAt ?? ""),
      }))
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    return Response.json({ churches });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/admin/churches
 * 새 교회를 등록하고 기본 설정·역할·부서와 최초 교회 관리자 초대를 생성합니다.
 * 초기화 도중 실패(status === "initializing") 시 동일 ID로 안전하게 재실행할 수 있습니다.
 */
export async function handleCreateChurch(ctx: PlatformApiContext): Promise<Response> {
  try {
    const { store, verified } = await requirePlatformAdmin(ctx);
    const body = (await ctx.request.json().catch(() => ({}))) as {
      churchId?: string;
      name?: string;
      subtitle?: string;
      storageProvider?: "b2" | "r2" | "local";
      initialAdminEmail?: string;
      initialAdminName?: string;
    };

    const name = String(body.name ?? "").trim();
    if (!name || name.length > 80) {
      return Response.json({ error: "교회 이름을 1~80자로 입력해 주세요." }, { status: 400 });
    }

    const churchId = body.churchId
      ? String(body.churchId).trim().toLowerCase()
      : `ch-${crypto.randomUUID().slice(0, 8)}`;

    if (!VALID_CHURCH_ID_RE.test(churchId) || churchId === "demo") {
      return Response.json(
        { error: "교회 ID는 영문 소문자·숫자·하이픈 2~48자여야 합니다." },
        { status: 400 },
      );
    }

    const existing = await store.getDoc(`churches/${churchId}`);
    if (existing && existing.data.status !== "initializing") {
      return Response.json({ error: "이미 등록된 교회 ID입니다." }, { status: 409 });
    }

    const now = new Date().toISOString();
    const storageProvider =
      body.storageProvider === "b2" || body.storageProvider === "r2" ? body.storageProvider : "r2";

    // 1) 초기화 중 상태로 선점 (완료 전에는 업무 접근 차단)
    await store.setDoc(`churches/${churchId}`, {
      id: churchId,
      name,
      subtitle: String(body.subtitle ?? "").trim(),
      storageProvider,
      mode: "unified",
      firestoreLayout: "scoped",
      status: "initializing",
      schemaVersion: 1,
      createdAt: existing?.data.createdAt ?? now,
      createdBy: verified.uid,
      updatedAt: now,
    });

    // 2) 기본 설정, 역할, 부서 템플릿 적용
    const writes: Array<{ type: "set"; path: string; data: Record<string, unknown> }> = [
      {
        type: "set",
        path: `churches/${churchId}/settings/church`,
        data: {
          churchId,
          name,
          subtitle: String(body.subtitle ?? "").trim(),
          schemaVersion: 1,
          updatedAt: now,
        },
      },
    ];

    for (const role of DEFAULT_ROLES_TEMPLATE) {
      writes.push({
        type: "set",
        path: `churches/${churchId}/roles/${role.id}`,
        data: { ...role, updatedAt: now },
      });
    }

    for (const dept of DEFAULT_DEPARTMENTS_TEMPLATE) {
      writes.push({
        type: "set",
        path: `churches/${churchId}/departments/${dept.id}`,
        data: { ...dept, active: true, updatedAt: now },
      });
    }

    // 3) 최초 교회 관리자 초대 생성 (7일 만료)
    const inviteId = randomCode("inv");
    const expiresAt = new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString();
    const invitation = {
      id: inviteId,
      churchId,
      churchName: name,
      targetEmail: String(body.initialAdminEmail ?? "").trim().toLowerCase(),
      targetName: String(body.initialAdminName ?? "최초 교회 관리자").trim(),
      memberId: null,
      roleAssignments: [{ roleId: "church_admin", departmentId: null }],
      status: "PENDING",
      expiresAt,
      createdBy: verified.uid,
      createdAt: now,
    };

    writes.push({
      type: "set",
      path: `churches/${churchId}/invitations/${inviteId}`,
      data: invitation,
    });

    // 4) 초기화 완료 -> active 전환 + 플랫폼 감사 로그
    writes.push({
      type: "set",
      path: `churches/${churchId}`,
      data: {
        id: churchId,
        name,
        subtitle: String(body.subtitle ?? "").trim(),
        storageProvider,
        mode: "unified",
        firestoreLayout: "scoped",
        status: "active",
        schemaVersion: 1,
        createdAt: existing?.data.createdAt ?? now,
        createdBy: verified.uid,
        updatedAt: now,
      },
    });

    writes.push({
      type: "set",
      path: `platformAuditLogs/${randomCode("plog")}`,
      data: {
        action: "CREATE_CHURCH",
        actorUid: verified.uid,
        churchId,
        after: { id: churchId, name, status: "active" },
        reason: "신규 교회 등록 및 최초 관리자 초대 생성",
        createdAt: now,
      },
    });

    await store.commitWrites(writes);

    return Response.json(
      {
        church: { id: churchId, name, subtitle: String(body.subtitle ?? "").trim(), status: "active", schemaVersion: 1 },
        invitation,
      },
      { status: 201 },
    );
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * PATCH /api/admin/churches/:churchId
 */
export async function handleUpdateChurchStatus(
  ctx: PlatformApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requirePlatformAdmin(ctx);
    if (!VALID_CHURCH_ID_RE.test(churchId)) {
      return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
    }
    const existing = await store.getDoc(`churches/${churchId}`);
    if (!existing) {
      return Response.json({ error: "등록되지 않은 교회입니다." }, { status: 404 });
    }
    const body = (await ctx.request.json().catch(() => ({}))) as {
      status?: "active" | "suspended";
      reason?: string;
    };
    if (body.status !== "active" && body.status !== "suspended") {
      return Response.json({ error: "상태는 active 또는 suspended만 허용됩니다." }, { status: 400 });
    }
    const now = new Date().toISOString();
    const updated = { ...existing.data, status: body.status, updatedAt: now };
    await store.commitWrites([
      { type: "set", path: `churches/${churchId}`, data: updated },
      {
        type: "set",
        path: `platformAuditLogs/${randomCode("plog")}`,
        data: {
          action: "UPDATE_CHURCH_STATUS",
          actorUid: verified.uid,
          churchId,
          before: { status: existing.data.status },
          after: { status: body.status },
          reason: String(body.reason ?? "").trim() || "운영 상태 변경",
          createdAt: now,
        },
      },
    ]);
    return Response.json({ church: updated });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * GET /api/admin/audit-logs
 */
export async function handlePlatformAuditLogs(ctx: PlatformApiContext): Promise<Response> {
  try {
    const { store } = await requirePlatformAdmin(ctx);
    const docs = await store.listDocs("platformAuditLogs");
    const logs = docs
      .map((d) => ({ id: d.id, ...d.data }))
      .sort((a, b) => String((b as Record<string, unknown>).createdAt ?? "").localeCompare(String((a as Record<string, unknown>).createdAt ?? "")))
      .slice(0, 100);
    return Response.json({ logs });
  } catch (err) {
    return errorResponse(err);
  }
}
