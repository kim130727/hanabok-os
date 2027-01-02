import { won } from "../modules/erp/expenseAmounts";
import { useCallback, useEffect, useRef, useState, type FormEvent } from "react";
import { ArrowRight, Check, FileCheck2, Send, X } from "lucide-react";
import { enqueueDemoPayable } from "../adapters/erpAdapter";
import { loadLocalWorkspace, updateLocalWorkspace } from "../local/localWorkspaceStore";
import { PortalHeader } from "../shell/Portal";
import { useTenant } from "../tenant/TenantContext";
import { adminApi, type AdminApprovalItem } from "./api";

const DEPT_LABELS: Record<string, string> = {
  education: "교육부",
  general: "행정실",
  worship: "예배부",
  mission: "선교부",
  finance: "재정부",
};

const INITIAL_DEMO_APPROVALS: AdminApprovalItem[] = [
  {
    id: "apr-demo-1",
    churchId: "demo",
    title: "교육부 주일학교 간식 및 교재 구입",
    docType: "EXPENSE",
    departmentId: "education",
    amount: 150000,
    description: "주일학교 분반 교재 및 간식 비용 지출결의",
    requesterUid: "demo-member",
    policyId: "demo-pol-1",
    policyVersion: 1,
    status: "IN_PROGRESS",
    currentStepIndex: 0,
    steps: [{ stepOrder: 1, approverUid: "demo-admin", status: "PENDING" }],
    erpPaymentExpenseId: null,
  },
  {
    id: "apr-demo-2",
    churchId: "demo",
    title: "예배부 방송실 마이크 케이블 교체 품의",
    docType: "OFFICIAL",
    departmentId: "worship",
    amount: 0,
    description: "노후 케이블 점검 및 교체 안내 공문",
    requesterUid: "demo-member",
    policyId: "demo-pol-2",
    policyVersion: 1,
    status: "IN_PROGRESS",
    currentStepIndex: 0,
    steps: [{ stepOrder: 1, approverUid: "demo-admin", status: "PENDING" }],
    erpPaymentExpenseId: null,
  },
];

export function ApprovalsInboxPage({ embedded = false }: { embedded?: boolean }) {
  const { activeTenant, getIdToken, user, setActiveModule } = useTenant();
  const churchId = activeTenant?.id ?? "";
  const isDemo = Boolean(activeTenant?.isDemo);

  const [mineOnly, setMineOnly] = useState(true);
  const [approvals, setApprovals] = useState<AdminApprovalItem[]>(() =>
    isDemo ? loadLocalWorkspace().approvals : [],
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");

  // 새 결재 상신
  const [docType, setDocType] = useState<"EXPENSE" | "OFFICIAL" | "GENERAL">("EXPENSE");
  const [title, setTitle] = useState("");
  const [departmentId, setDepartmentId] = useState("education");
  const [amount, setAmount] = useState("100000");
  const [description, setDescription] = useState("");

  const loadApprovals = useCallback(async () => {
    if (!churchId || isDemo) return;
    setLoading(true);
    setError("");
    try {
      const res = await adminApi.listApprovals(getIdToken, churchId, mineOnly);
      setApprovals(res.approvals);
    } catch (err) {
      setError(err instanceof Error ? err.message : "결재 목록을 불러오지 못했습니다.");
    } finally {
      setLoading(false);
    }
  }, [churchId, getIdToken, mineOnly, isDemo]);

  useEffect(() => {
    void loadApprovals();
  }, [loadApprovals]);

  const submission = useRef<{ key: string; id: string }>();
  const [submitting, setSubmitting] = useState(false);
  async function handleSubmit(e: FormEvent) {
    if (submitting) { e.preventDefault(); return; }
    e.preventDefault();
    setError("");
    setNotice("");
    let parsedAmount = 0;
    if (docType === "EXPENSE") {
      try { parsedAmount = won(amount); }
      catch { setError("지출 금액은 1원 이상의 정수로 입력하세요."); return; }
    }

    if (isDemo) {
      const newItem: AdminApprovalItem = {
        id: `apr-demo-${Date.now()}`,
        churchId: "demo",
        title: title.trim(),
        docType,
        departmentId,
        amount: parsedAmount,
        description: description.trim(),
        requesterUid: "demo-member",
        policyId: "demo-pol-1",
        policyVersion: 1,
        status: "IN_PROGRESS",
        currentStepIndex: 0,
        steps: [{ stepOrder: 1, approverUid: "demo-admin", status: "PENDING" }],
        erpPaymentExpenseId: null,
      };
      setApprovals((prev) => {
        const next = [newItem, ...prev];
        updateLocalWorkspace((ws) => {
          ws.approvals = next;
        });
        return next;
      });
      setTitle("");
      setDescription("");
      setNotice("로컬 결재 문서가 상신되었습니다. 아래 결재함에서 바로 승인하고 PC 파일로 저장할 수 있습니다.");
      return;
    }

    try {
      setSubmitting(true);
      const key = JSON.stringify([churchId, title.trim(), docType, departmentId, parsedAmount, description.trim()]);
      if (submission.current?.key !== key) submission.current = { key, id: crypto.randomUUID() };
      const { approval } = await adminApi.submitApproval(getIdToken, churchId, {
        requestId: submission.current.id,
        title: title.trim(),
        docType,
        departmentId,
        amount: parsedAmount,
        description: description.trim(),
      });
      if (!approval?.id || approval.churchId !== churchId) throw new Error("결재 문서 ID를 확인할 수 없습니다.");
      submission.current = undefined;
      setTitle("");
      setDescription("");
      setNotice("결재 문서가 상신되었습니다.");
      await loadApprovals();
    } catch (err) {
      setError(err instanceof Error ? err.message : "결재 상신에 실패했습니다.");
    } finally {
      setSubmitting(false);
    }
  }

  async function handleDecide(approvalId: string, decision: "APPROVE" | "REJECT") {
    setError("");
    setNotice("");

    if (isDemo) {
      const target = approvals.find((a) => a.id === approvalId);
      if (!target || target.status !== "IN_PROGRESS") return;
      let queuedId: string | null = null;
      if (decision === "APPROVE" && target.docType === "EXPENSE") {
        const queued = enqueueDemoPayable({
          title: target.title,
          departmentName: DEPT_LABELS[target.departmentId] ?? target.departmentId,
          amount: target.amount,
        });
        queuedId = String(queued.id);
      }
      setApprovals((prev) => {
        const next: AdminApprovalItem[] = prev.map((a) =>
          a.id !== approvalId
            ? a
            : {
                ...a,
                status: decision === "APPROVE" ? "APPROVED" : "REJECTED",
                steps: a.steps.map((s) => ({
                  ...s,
                  status: decision === "APPROVE" ? "APPROVED" : "REJECTED",
                })),
                erpPaymentExpenseId: queuedId,
              },
        );
        updateLocalWorkspace((ws) => {
          ws.approvals = next;
        });
        return next;
      });
      setNotice(
        queuedId
          ? "최종 승인되어 ERP 지급 대기함에 1건 자동 등록되었습니다. 상단 ERP 앱 → 지급 대기함 탭에서 확인하세요."
          : decision === "APPROVE"
            ? "승인 처리되었습니다."
            : "반려 처리되었습니다.",
      );
      return;
    }

    try {
      const res = await adminApi.decideApproval(getIdToken, churchId, approvalId, {
        decision,
        comment: decision === "APPROVE" ? "승인" : "반려",
      });
      setNotice(
        res.erpPaymentQueued
          ? "최종 승인되어 ERP 지급 대기함에 1건 자동 등록되었습니다."
          : decision === "APPROVE"
            ? "승인 처리되었습니다."
            : "반려 처리되었습니다.",
      );
      await loadApprovals();
    } catch (err) {
      setError(err instanceof Error ? err.message : "결재 처리에 실패했습니다.");
    }
  }

  if (!activeTenant) return null;

  const visibleApprovals = isDemo && mineOnly
    ? approvals.filter((a) => a.status === "IN_PROGRESS")
    : approvals;

  const content = (
    <main className="mx-auto max-w-6xl px-4 py-8">
      <div className="mb-6 flex flex-wrap items-center justify-between gap-4">
        <div>
          <p className="text-xs font-semibold uppercase tracking-wide text-indigo-700">
            {activeTenant.name} · Hanabok 전자결재
          </p>
          <h1 className="text-2xl font-bold text-slate-900">전자결재 · 결재함</h1>
          <p className="mt-1 text-xs text-slate-500">
            최종 승인된 지출결의서는 재정 ERP의 <strong>지급 대기함</strong>으로 자동 전달됩니다.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setMineOnly(true)}
            className={`rounded-xl px-3.5 py-2 text-xs font-semibold ${
              mineOnly ? "bg-indigo-600 text-white" : "bg-white text-slate-700 ring-1 ring-slate-200"
            }`}
          >
            내 차례 결재함
          </button>
          <button
            type="button"
            onClick={() => setMineOnly(false)}
            className={`rounded-xl px-3.5 py-2 text-xs font-semibold ${
              !mineOnly ? "bg-indigo-600 text-white" : "bg-white text-slate-700 ring-1 ring-slate-200"
            }`}
          >
            전체 결재 목록
          </button>
          <button
            type="button"
            onClick={() => setActiveModule("erp")}
            className="inline-flex items-center gap-1 rounded-xl bg-white px-3.5 py-2 text-xs font-semibold text-indigo-700 ring-1 ring-indigo-200 hover:bg-indigo-50"
          >
            ERP 지급 대기함 보기 <ArrowRight className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      {error && <div className="mb-4 rounded-xl bg-rose-50 px-4 py-3 text-sm text-rose-700">{error}</div>}
      {notice && <div className="mb-4 rounded-xl bg-emerald-50 px-4 py-3 text-sm text-emerald-800">{notice}</div>}

      <div className="grid gap-6 lg:grid-cols-3">
        <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <h2 className="flex items-center gap-1.5 text-sm font-bold text-slate-900">
            <Send className="h-4 w-4 text-indigo-600" /> 결재 문서 상신
          </h2>
          <form onSubmit={handleSubmit} className="mt-4 space-y-3 text-xs">
            <select
              value={docType}
              onChange={(e) => setDocType(e.target.value as "EXPENSE" | "OFFICIAL" | "GENERAL")}
              className="w-full rounded-lg border border-slate-300 px-2.5 py-2"
            >
              <option value="EXPENSE">지출결의서 (승인 시 ERP 지급대기 자동 연동)</option>
              <option value="OFFICIAL">공문서</option>
              <option value="GENERAL">일반 품의서</option>
            </select>
            <input
              required
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              placeholder="결재 제목"
              className="w-full rounded-lg border border-slate-300 px-3 py-2"
            />
            <select
              value={departmentId}
              onChange={(e) => setDepartmentId(e.target.value)}
              className="w-full rounded-lg border border-slate-300 px-2.5 py-2"
            >
              <option value="education">교육부 (education)</option>
              <option value="general">행정실 (general)</option>
              <option value="worship">예배부 (worship)</option>
              <option value="mission">선교부 (mission)</option>
              <option value="finance">재정부 (finance)</option>
            </select>
            {docType === "EXPENSE" && (
              <input
                type="text"
                inputMode="numeric"
                required
                value={amount}
                onChange={(e) => setAmount(e.target.value)}
                placeholder="금액 (원)"
                className="w-full rounded-lg border border-slate-300 px-3 py-2"
              />
            )}
            <textarea
              rows={3}
              value={description}
              onChange={(e) => setDescription(e.target.value)}
              placeholder="상세 내역"
              className="w-full rounded-lg border border-slate-300 px-3 py-2"
            />
            <button type="submit" disabled={submitting} className="portal-primary w-full py-2 text-xs">
              결재 상신
            </button>
          </form>
        </section>

        <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm lg:col-span-2">
          <h2 className="mb-3 flex items-center gap-1.5 text-sm font-bold text-slate-900">
            <FileCheck2 className="h-4 w-4 text-indigo-600" />
            {mineOnly ? "내 차례 결재 문서" : "전체 결재 문서"} ({visibleApprovals.length})
          </h2>
          {loading ? (
            <p className="text-sm text-slate-500">불러오는 중…</p>
          ) : visibleApprovals.length === 0 ? (
            <p className="text-sm text-slate-500">표시할 결재 문서가 없습니다.</p>
          ) : (
            <div className="divide-y divide-slate-100">
              {visibleApprovals.map((a) => {
                const currentStep = a.steps[a.currentStepIndex];
                const isMyTurn =
                  a.status === "IN_PROGRESS" &&
                  currentStep?.status === "PENDING" &&
                  (isDemo || currentStep.approverUid === user?.uid);

                return (
                  <div key={a.id} className="py-3.5 text-xs">
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div>
                        <div className="flex items-center gap-2">
                          <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-600">
                            {a.docType === "EXPENSE" ? "지출결의" : a.docType === "OFFICIAL" ? "공문" : "품의"}
                          </span>
                          <p className="font-bold text-slate-900">{a.title}</p>
                        </div>
                        <p className="mt-0.5 text-slate-500">
                          {DEPT_LABELS[a.departmentId] ?? a.departmentId}
                          {a.docType === "EXPENSE" ? ` · ${Number(a.amount).toLocaleString()}원` : ""} · 정책 v{a.policyVersion}
                        </p>
                        <p className="mt-1 text-[11px] text-slate-400">
                          결재선:{" "}
                          {a.steps
                            .map((s) => `${s.stepOrder}.${s.approverUid}(${s.status})`)
                            .join(" → ")}
                        </p>
                      </div>
                      <div className="flex items-center gap-2">
                        <span
                          className={`rounded-full px-2.5 py-0.5 text-[11px] font-semibold ${
                            a.status === "APPROVED"
                              ? "bg-emerald-50 text-emerald-700"
                              : a.status === "REJECTED"
                                ? "bg-rose-50 text-rose-700"
                                : "bg-amber-50 text-amber-700"
                          }`}
                        >
                          {a.status === "APPROVED" ? "승인됨" : a.status === "REJECTED" ? "반려됨" : "결재 진행중"}
                        </span>
                        {a.erpPaymentExpenseId && (
                          <button
                            type="button"
                            onClick={() => setActiveModule("erp")}
                            className="rounded-full bg-indigo-50 px-2 py-0.5 text-[10px] font-semibold text-indigo-700 hover:bg-indigo-100"
                          >
                            ERP 지급대기 등록됨 →
                          </button>
                        )}
                      </div>
                    </div>
                    {isMyTurn && (
                      <div className="mt-3 flex gap-2">
                        <button
                          type="button"
                          onClick={() => void handleDecide(a.id, "APPROVE")}
                          className="inline-flex items-center gap-1 rounded-lg bg-indigo-600 px-3 py-1.5 font-semibold text-white hover:bg-indigo-700"
                        >
                          <Check className="h-3.5 w-3.5" /> 승인
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleDecide(a.id, "REJECT")}
                          className="inline-flex items-center gap-1 rounded-lg border border-rose-200 px-3 py-1.5 font-semibold text-rose-700 hover:bg-rose-50"
                        >
                          <X className="h-3.5 w-3.5" /> 반려
                        </button>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </div>
    </main>
  );

  if (embedded) return content;

  return (
    <div className="min-h-screen bg-slate-50">
      <PortalHeader />
      {content}
    </div>
  );
}
