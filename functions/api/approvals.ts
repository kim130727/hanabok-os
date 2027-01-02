import { won } from "../../src/modules/erp/expenseAmounts";
import {
  AuthError,
  authenticateRequest,
  getChurchAccess,
  hasChurchPermission,
  isChurchAdmin,
  loadChurchRoles,
  VALID_CHURCH_ID_RE,
} from "../_lib/authorization";
import type { VerifiedFirebaseToken } from "../_lib/firebaseAuth";
import { createFirestoreRestStore, type FirestoreStore } from "../_lib/firestoreRest";
import type { WorkerEnv } from "../_lib/tenantConfig";

export interface ApprovalApiContext {
  request: Request;
  env: WorkerEnv;
  store?: FirestoreStore | null;
  verifyToken?: (token: string, projectId: string) => Promise<VerifiedFirebaseToken>;
}

interface ApprovalStep {
  stepOrder: number;
  approverUid: string;
  status: "PENDING" | "APPROVED" | "REJECTED";
  decidedAt?: string | null;
  comment?: string;
}

function getStore(ctx: ApprovalApiContext): FirestoreStore {
  const store = ctx.store !== undefined ? ctx.store : createFirestoreRestStore(ctx.env);
  if (!store) {
    throw new AuthError(503, "신뢰 서버 Firestore 연결이 구성되지 않았습니다.");
  }
  return store;
}

function randomId(prefix: string): string {
  const bytes = new Uint8Array(10);
  crypto.getRandomValues(bytes);
  return `${prefix}-${Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("")}`;
}

function errorResponse(err: unknown): Response {
  if (err instanceof AuthError) {
    return Response.json({ error: err.message }, { status: err.status });
  }
  return Response.json(
    { error: err instanceof Error ? err.message : "결재 처리 중 오류가 발생했습니다." },
    { status: 500 },
  );
}

async function requireActiveChurchMember(ctx: ApprovalApiContext, churchId: string) {
  if (!VALID_CHURCH_ID_RE.test(churchId)) {
    throw new AuthError(400, "유효하지 않은 교회 ID입니다.");
  }
  const store = getStore(ctx);
  const verified = await authenticateRequest(ctx.request, ctx.env, {
    verifyToken: ctx.verifyToken,
  });
  const churchDoc = await store.getDoc(`churches/${churchId}`);
  if (!churchDoc || churchDoc.data.status !== "active") {
    throw new AuthError(404, "활성화된 교회를 찾을 수 없습니다.");
  }
  const access = await getChurchAccess(store, churchId, verified.uid);
  if (!access?.active) {
    throw new AuthError(403, "해당 교회의 활성 소속 권한이 없습니다.");
  }
  const rolesMap = await loadChurchRoles(store, churchId);
  return { store, verified, access, rolesMap };
}

/**
 * GET /api/churches/:churchId/approvals?mine=true
 */
export async function handleListApprovals(
  ctx: ApprovalApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requireActiveChurchMember(ctx, churchId);
    const mine = new URL(ctx.request.url).searchParams.get("mine") === "true";
    const docs = await store.listDocs(`churches/${churchId}/approvals`);
    let items = docs.map((d) => ({ id: d.id, ...d.data }));
    if (mine) {
      items = items.filter((item) => {
        const rec = item as Record<string, unknown>;
        if (rec.status !== "IN_PROGRESS") return false;
        const steps = Array.isArray(rec.steps) ? (rec.steps as ApprovalStep[]) : [];
        const currentStep = steps[Number(rec.currentStepIndex ?? 0)];
        return currentStep?.status === "PENDING" && currentStep.approverUid === verified.uid;
      });
    }
    items.sort((a, b) =>
      String((b as Record<string, unknown>).updatedAt ?? "").localeCompare(
        String((a as Record<string, unknown>).updatedAt ?? ""),
      ),
    );
    return Response.json({ approvals: items });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/approvals
 * 결재 문서를 상신합니다. 정책 버전과 실제 결재자를 스냅샷으로 고정하며,
 * 본인 결재·결재자 공석·타 교회 문서 연결을 상신 전에 차단합니다.
 */
export async function handleSubmitApproval(
  ctx: ApprovalApiContext,
  churchId: string,
): Promise<Response> {
  try {
    const { store, verified } = await requireActiveChurchMember(ctx, churchId);
    const body = (await ctx.request.json().catch(() => ({}))) as {
      title?: string;
      docType?: "EXPENSE" | "OFFICIAL" | "GENERAL";
      departmentId?: string;
      amount?: number;
      requestId?: string;
      sourceDocumentId?: string | null;
      sourceChurchId?: string | null;
      description?: string;
    };

    if (body.sourceChurchId && body.sourceChurchId !== churchId) {
      return Response.json({ error: "다른 교회의 문서를 연결할 수 없습니다." }, { status: 403 });
    }

    const title = String(body.title ?? "").trim();
    if (!title) {
      return Response.json({ error: "결재 제목을 입력해 주세요." }, { status: 400 });
    }
    const docType = body.docType ?? "EXPENSE";
    const departmentId = String(body.departmentId ?? "").trim();
    if (!departmentId) {
      return Response.json({ error: "부서를 선택해 주세요." }, { status: 400 });
    }
    if (!["EXPENSE", "OFFICIAL", "GENERAL"].includes(docType)) {
      return Response.json({ code: "UNSUPPORTED", error: "지원하지 않는 결재 유형입니다." }, { status: 400 });
    }
    if (body.requestId !== undefined && (typeof body.requestId !== "string" || !/^[a-zA-Z0-9-]{1,100}$/.test(body.requestId))) {
      return Response.json({ error: "요청 ID 오류" }, { status: 400 });
    }
    let amount = 0;
    try {
      if (docType === "EXPENSE" || (body.amount != null && body.amount !== 0)) amount = won(body.amount);
    } catch {
      return Response.json({ error: "올바른 금액을 입력해 주세요." }, { status: 400 });
    }

    // 원문 문서가 지정된 경우 반드시 같은 교회 컬렉션에 존재하는지 검증
    if (body.sourceDocumentId) {
      const srcDoc = await store.getDoc(
        `churches/${churchId}/documents/${String(body.sourceDocumentId).trim()}`,
      );
      if (!srcDoc) {
        return Response.json(
          { error: "같은 교회에 등록된 원문 문서를 찾을 수 없습니다." },
          { status: 404 },
        );
      }
    }

    // 매칭되는 기본 결재선 정책 찾기
    const policies = await store.listDocs(`churches/${churchId}/approvalPolicies`);
    const matched = policies.find((p) => {
      if (p.data.docType !== docType || p.data.departmentId !== departmentId) return false;
      const min = Number(p.data.minAmount ?? 0);
      const max =
        p.data.maxAmount === null || p.data.maxAmount === undefined
          ? Number.POSITIVE_INFINITY
          : Number(p.data.maxAmount);
      return amount >= min && amount <= max;
    });

    if (!matched) {
      return Response.json(
        { error: "해당 문서 종류·부서·금액 구간에 맞는 결재선 정책이 없습니다." },
        { status: 400 },
      );
    }

    const approverUids = Array.isArray(matched.data.approverUids)
      ? matched.data.approverUids.filter((u): u is string => typeof u === "string" && Boolean(u))
      : [];
    if (approverUids.length === 0) {
      return Response.json({ error: "결재자가 공석이어서 상신할 수 없습니다." }, { status: 400 });
    }
    if (approverUids.includes(verified.uid)) {
      return Response.json({ error: "본인이 결재선에 포함된 문서는 상신할 수 없습니다." }, { status: 400 });
    }

    // 모든 결재자가 현재 활성 소속인지 확인
    for (const uid of approverUids) {
      const a = await getChurchAccess(store, churchId, uid);
      if (!a?.active) {
        return Response.json(
          { error: `결재자(${uid})가 비활성 상태입니다. 교회 관리자에게 결재선 갱신을 요청해 주세요.` },
          { status: 409 },
        );
      }
    }

    const now = new Date().toISOString();
    const approvalId = body.requestId
      ? "apr_" + encodeURIComponent(verified.uid) + "_" + body.requestId
      : randomId("apr");
    const steps: ApprovalStep[] = approverUids.map((uid, idx) => ({
      stepOrder: idx + 1,
      approverUid: uid,
      status: "PENDING",
      decidedAt: null,
      comment: "",
    }));

    const approval = {
      id: approvalId,
      churchId,
      title,
      docType,
      departmentId,
      amount,
      description: String(body.description ?? "").trim(),
      sourceDocumentId: body.sourceDocumentId ? String(body.sourceDocumentId).trim() : null,
      requesterUid: verified.uid,
      policyId: matched.id,
      policyVersion: Number(matched.data.version ?? 1),
      status: "IN_PROGRESS",
      currentStepIndex: 0,
      steps,
      migrated: false,
      erpPaymentExpenseId: null,
      createdAt: now,
      updatedAt: now,
    };

    const path = "churches/" + churchId + "/approvals/" + approvalId;
    if (!await store.createDocIfAbsent(path, approval)) {
      const prior = (await store.getDoc(path))?.data;
      if (prior && prior.requesterUid === verified.uid && prior.amount === amount &&
          prior.departmentId === departmentId && prior.docType === docType && prior.title === title &&
          prior.description === approval.description && prior.sourceDocumentId === approval.sourceDocumentId) {
        return Response.json({ approval: prior });
      }
      return Response.json({ error: "이미 사용한 결재 요청 ID입니다." }, { status: 409 });
    }
    return Response.json({ approval }, { status: 201 });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/approvals/:approvalId/decision
 * 승인/반려 시 서버에서 현재 소속, 결재자 역할·부서 권한, 결재 순서, 문서 상태를 재검증합니다.
 * 최종 승인된 지출결의서는 원문 approvalId를 키로 ERP 지급대기에 단 한 번만 등록합니다.
 */
export async function handleDecideApproval(
  ctx: ApprovalApiContext,
  churchId: string,
  approvalId: string,
): Promise<Response> {
  try {
    const { store, verified, access, rolesMap } = await requireActiveChurchMember(ctx, churchId);
    const body = (await ctx.request.json().catch(() => ({}))) as {
      decision?: "APPROVE" | "REJECT";
      comment?: string;
    };

    if (body.decision !== "APPROVE" && body.decision !== "REJECT") {
      return Response.json({ error: "decision은 APPROVE 또는 REJECT여야 합니다." }, { status: 400 });
    }

    const doc = await store.getDoc(`churches/${churchId}/approvals/${approvalId}`);
    if (!doc) {
      return Response.json({ error: "결재 문서를 찾을 수 없습니다." }, { status: 404 });
    }

    const approval = doc.data;
    if (approval.status !== "IN_PROGRESS") {
      return Response.json({ error: "이미 완료되었거나 반려된 결재 문서입니다." }, { status: 409 });
    }

    const departmentId = String(approval.departmentId ?? "");
    // 현재 시점의 결재 권한 재검증 (역할 회수·교체 후 열린 화면에서의 승인 차단)
    if (!hasChurchPermission(access, rolesMap, "erp.approval.decide", departmentId)) {
      return Response.json(
        { error: "현재 해당 부서의 결재 승인 권한이 없습니다." },
        { status: 403 },
      );
    }

    const steps = Array.isArray(approval.steps) ? (approval.steps as ApprovalStep[]) : [];
    const currentIdx = Number(approval.currentStepIndex ?? 0);
    const currentStep = steps[currentIdx];
    if (!currentStep || currentStep.status !== "PENDING") {
      return Response.json({ error: "현재 처리할 수 있는 결재 단계가 아닙니다." }, { status: 409 });
    }
    if (currentStep.approverUid !== verified.uid) {
      return Response.json({ error: "현재 차례의 지정 결재자가 아닙니다." }, { status: 403 });
    }
    if (approval.requesterUid === verified.uid) {
      return Response.json({ error: "본인이 상신한 문서는 승인할 수 없습니다." }, { status: 403 });
    }

    const now = new Date().toISOString();
    const nextSteps = steps.map((s, idx) =>
      idx === currentIdx
        ? {
            ...s,
            status: body.decision === "APPROVE" ? ("APPROVED" as const) : ("REJECTED" as const),
            decidedAt: now,
            comment: String(body.comment ?? "").trim(),
          }
        : s,
    );

    const isRejected = body.decision === "REJECT";
    const isFinalApproved = !isRejected && currentIdx >= steps.length - 1;
    const nextStatus = isRejected
      ? "REJECTED"
      : isFinalApproved
        ? "APPROVED"
        : "IN_PROGRESS";

    let erpPaymentQueued = false;
    let erpPaymentExpenseId: string | null =
      typeof approval.erpPaymentExpenseId === "string" ? approval.erpPaymentExpenseId : null;

    // 최종 승인된 지출결의서(이관 문서 제외)만 원문 ID를 키로 ERP 지급대기에 1회 등록
    if (isFinalApproved && approval.docType === "EXPENSE" && approval.migrated !== true) {
      const expensePath = `churches/${churchId}/expenses/${approvalId}`;
      const created = await store.createDocIfAbsent(expensePath, {
        id: approvalId,
        churchId,
        sourceApprovalId: approvalId,
        fiscalYear: new Date().getFullYear(),
        departmentId,
        title: String(approval.title ?? "지출결의"),
        amount: Number(approval.amount ?? 0),
        paidAmount: 0,
        status: "PAYMENT_PENDING",
        statusLabel: "지급대기",
        approvalStatus: "APPROVED",
        requesterUid: String(approval.requesterUid ?? ""),
        approvedAt: now,
        updatedAt: now,
      });
      erpPaymentQueued = created;
      erpPaymentExpenseId = approvalId;
    }

    const updatedApproval = {
      ...approval,
      status: nextStatus,
      currentStepIndex: isFinalApproved || isRejected ? currentIdx : currentIdx + 1,
      steps: nextSteps,
      erpPaymentExpenseId,
      updatedAt: now,
    };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/approvals/${approvalId}`, data: updatedApproval },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: body.decision === "APPROVE" ? "APPROVE_DOCUMENT" : "REJECT_DOCUMENT",
          actorUid: verified.uid,
          approvalId,
          stepOrder: currentStep.stepOrder,
          after: { status: nextStatus, erpPaymentExpenseId },
          reason: String(body.comment ?? "").trim() || body.decision,
          createdAt: now,
        },
      },
    ]);

    return Response.json({
      approval: updatedApproval,
      erpPaymentQueued,
    });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/approvals/:approvalId/reassign
 * 진행 중인 문서의 결재자를 별도 사유와 함께 재지정합니다 (교회 관리자 전용).
 */
export async function handleReassignApproval(
  ctx: ApprovalApiContext,
  churchId: string,
  approvalId: string,
): Promise<Response> {
  try {
    const { store, verified, access, rolesMap } = await requireActiveChurchMember(ctx, churchId);
    if (!isChurchAdmin(access, rolesMap)) {
      return Response.json({ error: "교회 관리자만 진행 중인 결재자를 재지정할 수 있습니다." }, { status: 403 });
    }

    const body = (await ctx.request.json().catch(() => ({}))) as {
      stepOrder?: number;
      newApproverUid?: string;
      reason?: string;
    };
    const newApproverUid = String(body.newApproverUid ?? "").trim();
    const reason = String(body.reason ?? "").trim();
    if (!newApproverUid || !reason) {
      return Response.json({ error: "새 결재자와 재지정 사유를 모두 입력해 주세요." }, { status: 400 });
    }

    const doc = await store.getDoc(`churches/${churchId}/approvals/${approvalId}`);
    if (!doc || doc.data.status !== "IN_PROGRESS") {
      return Response.json({ error: "진행 중인 결재 문서를 찾을 수 없습니다." }, { status: 404 });
    }
    if (doc.data.requesterUid === newApproverUid) {
      return Response.json({ error: "기안자 본인을 결재자로 지정할 수 없습니다." }, { status: 400 });
    }

    const newAccess = await getChurchAccess(store, churchId, newApproverUid);
    if (!newAccess?.active) {
      return Response.json({ error: "새 결재자가 해당 교회의 활성 소속이 아닙니다." }, { status: 400 });
    }

    const steps = Array.isArray(doc.data.steps) ? (doc.data.steps as ApprovalStep[]) : [];
    const targetStepOrder = Number(body.stepOrder ?? (Number(doc.data.currentStepIndex ?? 0) + 1));
    const idx = steps.findIndex((s) => s.stepOrder === targetStepOrder && s.status === "PENDING");
    if (idx === -1) {
      return Response.json({ error: "재지정 가능한 대기 중 결재 단계를 찾을 수 없습니다." }, { status: 404 });
    }

    const prevApproverUid = steps[idx].approverUid;
    const now = new Date().toISOString();
    const nextSteps = steps.map((s, i) =>
      i === idx ? { ...s, approverUid: newApproverUid } : s,
    );
    const updated = { ...doc.data, steps: nextSteps, updatedAt: now };

    await store.commitWrites([
      { type: "set", path: `churches/${churchId}/approvals/${approvalId}`, data: updated },
      {
        type: "set",
        path: `churches/${churchId}/auditLogs/${randomId("log")}`,
        data: {
          action: "REASSIGN_APPROVER",
          actorUid: verified.uid,
          approvalId,
          before: { stepOrder: targetStepOrder, approverUid: prevApproverUid },
          after: { stepOrder: targetStepOrder, approverUid: newApproverUid },
          reason,
          createdAt: now,
        },
      },
    ]);

    return Response.json({ approval: updated });
  } catch (err) {
    return errorResponse(err);
  }
}

/**
 * POST /api/churches/:churchId/erp/payments/:expenseId/confirm
 * 최종 승인되어 지급대기에 등록된 건의 실제 지급 확정 (재정 지급 확정 권한 필요).
 */
export async function handleConfirmPayment(
  ctx: ApprovalApiContext,
  churchId: string,
  expenseId: string,
): Promise<Response> {
  try {
    const { store, verified, access, rolesMap } = await requireActiveChurchMember(ctx, churchId);
    if (!expenseId || expenseId.includes("/") || expenseId === "." || expenseId === "..") {
      return Response.json({ error: "잘못된 지급 대상입니다." }, { status: 400 });
    }
    const expenseDoc = await store.getDoc(`churches/${churchId}/expenses/${expenseId}`);
    if (!expenseDoc) {
      return Response.json({ error: "지급대기 지출 건을 찾을 수 없습니다." }, { status: 404 });
    }
    const expense = expenseDoc.data;
    const departmentId = String(expense.departmentId ?? "");
    if (!hasChurchPermission(access, rolesMap, "erp.payment.confirm", departmentId)) {
      return Response.json(
        { error: "해당 부서의 재정 지급 확정 권한이 없습니다." },
        { status: 403 },
      );
    }
    if (expense.status !== "PAYMENT_PENDING") {
      return Response.json({ error: "지급대기 상태의 지출만 지급 확정할 수 있습니다." }, { status: 409 });
    }

    // The OS may use the same storage key for both documents. Verify both links.
    const source = expense.sourceApprovalId;
    if (expense.id !== expenseId || expense.churchId !== churchId ||
        expense.approvalStatus !== "APPROVED" || typeof source !== "string" ||
        !source.trim() || source.includes("/") || source === "." || source === "..") {
      return Response.json({ error: "지급 대상의 결재 연결을 확인하세요." }, { status: 409 });
    }
    const approval = (await store.getDoc("churches/" + churchId + "/approvals/" + source))?.data;
    if (!approval || approval.id !== source || approval.churchId !== churchId ||
        approval.docType !== "EXPENSE" || approval.status !== "APPROVED" ||
        approval.erpPaymentExpenseId !== expenseId || approval.amount !== expense.amount ||
        approval.departmentId !== expense.departmentId || approval.migrated === true) {
      return Response.json({ error: "결재 원본과 지급 대상이 일치하지 않습니다." }, { status: 409 });
    }

    // This endpoint only supports full settlement. Preserve legacy bodyless requests.
    const raw = await ctx.request.text();
    let body: { amount?: number } = {};
    try {
      if (raw) body = JSON.parse(raw);
      const balance = won(expense.amount) - Number(expense.paidAmount ?? 0);
      won(balance);
      if (raw && won(body.amount) !== balance) throw new Error();
    } catch {
      return Response.json({ error: "지급 금액이 잔액과 일치하지 않습니다." }, { status: 400 });
    }
    const now = new Date().toISOString();
    const updated = {
      ...expense,
      paidAmount: won(expense.amount),
      status: "PAID",
      statusLabel: "지급완료",
      paidByUid: verified.uid,
      paidAt: now,
      updatedAt: now,
    };

    // Atomic create precondition prevents concurrent confirmations from both committing.
    const logPath = "churches/" + churchId + "/auditLogs/paid_" + expenseId;
    await store.commitWrites([
      { type: "set", path: "churches/" + churchId + "/expenses/" + expenseId, data: updated },
      {
        type: "create",
        path: logPath,
        data: {
          action: "CONFIRM_PAYMENT",
          actorUid: verified.uid,
          expenseId,
          before: { status: expense.status },
          after: { status: "PAID", paidAmount: updated.paidAmount },
          reason: "재정 지급 확정",
          createdAt: now,
        },
      },
    ]).catch(async err => {
      if (await store.getDoc(logPath)) throw new AuthError(409, "이미 확정된 지급입니다.");
      throw err;
    });

    return Response.json({ expense: updated });
  } catch (err) {
    return errorResponse(err);
  }
}
