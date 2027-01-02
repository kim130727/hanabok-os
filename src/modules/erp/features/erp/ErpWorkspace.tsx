import { won, expenseAmounts } from "../../expenseAmounts";
import { checkDraft, checkExpenseAction } from "../../erpReceipt";
import { ApprovalSubmitModal } from "../../components/ApprovalSubmitModal";
import { PaymentQueue } from "../../PaymentQueue";
import type { PaymentsPort } from "../../../contracts/v1/ports";
import { Tools, exportReport } from "../../Tools";
import { lazy, Suspense, useCallback, useEffect, useState } from "react";
import { CheckCircle2, Download, Plus, Upload } from "lucide-react";
const FinancePanel=lazy(()=>import("../../FinancePanel"));
const ReceiptPanel=lazy(()=>import("../../ReceiptPanel"));
const OfferingPanel = lazy(() => import("../../OfferingPanel"));
const BudgetPanel = lazy(() => import("../../BudgetPanel"));

type ApiRequest = <T>(path: string, init?: RequestInit) => Promise<T>;

interface BudgetVersionItem {
  id: number;
  fiscal_year: number;
  version_no: number;
  title: string;
  status: string;
  status_label: string;
  approved_at: string | null;
}

export interface BudgetLineItem {
  report_key?: string;
  id: number;
  department_id?: number;
  item_id?: number;
  item_code: string;
  item_name: string;
  direction: "INCOME" | "EXPENSE";
  category_name: string;
  department_name: string;
  amount: number | null;
  approved_amount: number;
  reserved_amount: number;
  executed_amount: number;
  available_amount: number;
  basis_note: string;
}

interface BudgetsResponse {
  permissions: {
    can_manage_budget: boolean;
    can_approve_budget: boolean;
    can_create_expense: boolean;
    can_confirm_payment: boolean;
  };
  fiscal_years: Array<{ id: number; year: number; status: string }>;
  versions: BudgetVersionItem[];
  selected_version_id: number | null;
  lines: BudgetLineItem[];
}

interface ExpenseItem {
  id: number;
  fiscal_year: number;
  title: string;
  total_amount: number;
  paid_amount: number;
  remaining_amount: number;
  status: string;
  status_label: string;
  approval_document_id: number | null;
  approval_status: string | null;
  can_view_document?: boolean;
}

function fmtWon(val: number | null | undefined): string {
  if (val === null || val === undefined) return "미편성";
  return `${val.toLocaleString("ko-KR")}원`;
}

export default function ErpWorkspace({
  apiRequest,
  reportUrl,
  paymentsPort,
  extendedTerms,
  initialSubTab,
}: {
  reportUrl?: (year: number) => string;
  apiRequest: ApiRequest;
  paymentsPort?: PaymentsPort;
  extendedTerms?: boolean;
  initialSubTab?: "budget" | "payments" | "recurring" | "donations" | "accounting";
}) {
  const [planning, showPlanning] = useState(false);
  const [batch, setBatch] = useState<number>();
  const [target, setTarget] = useState<ExpenseItem>();
  const [refresh, setRefresh] = useState(0);
  const [budgets, setBudgets] = useState<BudgetsResponse | null>(null);
  const [expenses, setExpenses] = useState<ExpenseItem[]>([]);
  const [selectedVersionId, setSelectedVersionId] = useState<number | null>(
    null,
  );
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");

  // 지출 신청 초안 폼
  useEffect(() => {
    if (budgets && location.pathname === "/expense/")
      document.getElementById("expense")?.scrollIntoView();
  }, [!!budgets]);
  const [allocations, allocate] = useState<
    Array<{ budget_line_id: number; amount: number; memo: string }>
  >([]);
  const [expTitle, setExpTitle] = useState("");
  const [expLineId, setExpLineId] = useState<string>("");
  const [expAmount, setExpAmount] = useState("");
  const [expMemo, setExpMemo] = useState("");

  // 확장 탭 상태 (지급 대기함 + ERP-04/05/06)
  const [subTab, setSubTab] = useState<
    "budget" | "payments" | "recurring" | "donations" | "accounting" | "receipts" | "finance"
  >(initialSubTab ?? "budget");
  const [schedules, setSchedules] = useState<
    Array<{
      id: number;
      title: string;
      vendor_name: string;
      cycle_label: string;
      expected_amount: number;
      start_date: string;
      end_date: string | null;
      occurrences?: Array<{ occurrence_date: string; status_label: string }>;
    }>
  >([]);
  const [funds, setFunds] = useState<
    Array<{
      id: number;
      code: string;
      name: string;
      opening_balance: number;
      inflow: number;
      outflow: number;
      ending_balance: number;
    }>
  >([]);
  const [donations, setDonations] = useState<
    Array<{
      id: number;
      donated_date: string;
      donor_display: string;
      total_amount: number;
      note: string;
    }>
  >([]);
  const [journalEntries, setJournalEntries] = useState<
    Array<{
      id: number;
      entry_no: string;
      entry_date: string;
      description: string;
      status_label: string;
      total_debit: number;
    }>
  >([]);
  const [bankTxs, setBankTxs] = useState<
    Array<{
      id: number;
      external_key: string;
      tx_date: string;
      amount: number;
      counterparty: string;
      status_label: string;
    }>
  >([]);

  const loadAll = useCallback(async (verId?: number | null) => {
    setLoading(true);
    setError("");
    try {
      const q = verId ? `?version_id=${verId}` : "";
      const [bRes, eRes] = await Promise.all([
        apiRequest<BudgetsResponse>(`/api/v1/erp/budgets/${q}`),
        apiRequest<{ expenses: ExpenseItem[] }>("/api/v1/erp/expenses/"),
      ]);
      setBudgets(bRes);
      setSelectedVersionId(bRes.selected_version_id);
      setExpenses(eRes.expenses);
    } catch (e) {
      setError(
        e instanceof Error
          ? e.message
          : "재정/예산 정보를 불러오지 못했습니다.",
      );
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadAll();
  }, [loadAll]);

  useEffect(() => {
    if (subTab === "recurring") {
      void apiRequest<{ schedules: typeof schedules }>("/api/v1/erp/recurring/")
        .then((r) => setSchedules(r.schedules))
        .catch((e) =>
          setError(e instanceof Error ? e.message : "정기지출 조회 실패"),
        );
    } else if (subTab === "donations") {
      // Weekly view and legacy finance lists have distinct grants.
      if (extendedTerms && !budgets?.permissions.can_manage_budget) return;
      void Promise.all([
        apiRequest<{ funds: typeof funds }>("/api/v1/erp/funds/"),
        apiRequest<{ donations: typeof donations }>("/api/v1/erp/donations/"),
      ])
        .then(([f, d]) => {
          setFunds(f.funds);
          setDonations(d.donations);
        })
        .catch((e) =>
          setError(e instanceof Error ? e.message : "헌금/기금 조회 실패"),
        );
    } else if (subTab === "accounting") {
      void Promise.all([
        apiRequest<{ entries: typeof journalEntries }>(
          "/api/v1/erp/journal-entries/",
        ),
        apiRequest<{ transactions: typeof bankTxs }>(
          "/api/v1/erp/bank-reconciliations/",
        ),
      ])
        .then(([j, b]) => {
          setJournalEntries(j.entries);
          setBankTxs(b.transactions);
        })
        .catch((e) =>
          setError(
            e instanceof Error
              ? e.message
              : "회계/은행 대사 권한이 없거나 조회 실패",
          ),
        );
    }
  }, [subTab, refresh, extendedTerms, budgets?.permissions.can_manage_budget]);

  const currentVersion =
    budgets?.versions.find((v) => v.id === selectedVersionId) || null;
  const expenseLines = (budgets?.lines || []).filter(
    (l) => l.direction === "EXPENSE",
  );

  const totals = (budgets?.lines || []).reduce(
    (acc, l) => {
      if (l.direction === "INCOME") acc.income += l.approved_amount;
      else {
        acc.expense += l.approved_amount;
        acc.reserved += l.reserved_amount;
        acc.executed += l.executed_amount;
        acc.available += l.available_amount;
      }
      return acc;
    },
    { income: 0, expense: 0, reserved: 0, executed: 0, available: 0 },
  );

  const [importYear, setImportYear] = useState(String(new Date().getFullYear()));
  const [batchYear, setBatchYear] = useState<number>();
  async function handleBudgetUpload(file: File) {
    setError("");
    setNotice("");
    try {
      const form = new FormData();
      form.append("file", file);
      if (!/^2\d{3}$/.test(importYear)) throw Error("가져올 회계연도를 확인하세요.");
      form.append("year", importYear);
      const json = await apiRequest<{
        batch: {
          id: number;
          filename: string;
          summary: {
            recalculated_income: number;
            recalculated_expense: number;
            formula_error_count: number;
            missing_income_subtotal?: boolean;
            income_difference?: number | null;
          };
        };
      }>("/api/v1/erp/budget-imports/", { method: "POST", body: form });
      if (!json.batch?.id || !json.batch.summary) throw Error("예산 이관 결과가 없습니다.");
      setBatchYear(Number(importYear));
      setBatch(json.batch.id);
      const s = json.batch.summary;
      setNotice(
        `예산 파일 스테이징 완료 (${json.batch.filename}): 수입 ${fmtWon(s.recalculated_income)}, 지출 ${fmtWon(s.recalculated_expense)}, 수식오류 ${s.formula_error_count}건` +
        (s.missing_income_subtotal ? " · 수입 소계 누락" : "") +
        (s.income_difference ? " · 수입 상세와 원본 합계 차이 " + fmtWon(s.income_difference) : ""),
      );
      await loadAll(selectedVersionId);
    } catch (err) {
      setError(err instanceof Error ? err.message : "예산 업로드 오류");
    }
  }

  async function handleApproveVersion() {
    if (!currentVersion) return;
    setError("");
    setNotice("");
    try {
      await apiRequest(
        `/api/v1/erp/budget-versions/${currentVersion.id}/approve/`,
        { method: "POST" },
      );
      setNotice(`${currentVersion.title} 예산이 확정(집행중)되었습니다.`);
      await loadAll(currentVersion.id);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "예산 확정에 실패했습니다.",
      );
    }
  }

  const [creating, setCreating] = useState(false);
  let entered = 0;
  try { entered = won(expAmount); } catch { /* Show errors on submit. */ }

  async function handleCreateExpense(e: React.FormEvent) {
    e.preventDefault();
    if (creating || !currentVersion || !expLineId) return;
    const department = expenseLines.find(
      (l) => l.id === Number(expLineId),
    )?.department_id;
    if (
      allocations.some(
        (a) =>
          expenseLines.find((l) => l.id === a.budget_line_id)?.department_id !==
          department,
      )
    ) {
      setError("같은 부서의 과목만 함께 신청하세요.");
      return;
    }
    setError("");
    setNotice("");
    try {
      setCreating(true);
      const { lines, total } = expenseAmounts({
        lines: [...allocations, { budget_line_id: Number(expLineId), amount: expAmount, memo: expMemo }],
      });
      const result = await apiRequest<Parameters<typeof checkDraft>[0]>("/api/v1/erp/expenses/", {
        method: "POST",
        body: JSON.stringify({
          budget_version_id: currentVersion.id, title: expTitle,
          department_id: department, description: expMemo, lines,
        }),
      });
      checkDraft(result, total, expenses.map(e => e.id));
      allocate([]);
      setExpTitle("");
      setExpAmount("");
      setExpMemo("");
      setNotice("지출 신청 초안이 생성되었습니다.");
      await loadAll(currentVersion.id);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "지출 신청 작성에 실패했습니다.",
      );
    } finally {
      setCreating(false);
    }
  }

  const [paying, setPaying] = useState(false);
  const [references] = useState(() => new Map<number, string>());
  async function handleConfirmPayment(expense: ExpenseItem) {
    if (
      !confirm(
        (references.has(expense.id)
          ? "이전 참조번호 " +
            references.get(expense.id) +
            "의 미처리를 확인한 경우에만 재시도하세요.\n"
          : "") +
          expense.title +
          " 잔액 " +
          fmtWon(expense.remaining_amount) +
          "의 실제 지급을 확인하시겠습니까?",
      )
    )
      return;
    if (paying) return;
    setPaying(true);
    if (!references.has(expense.id))
      references.set(expense.id, crypto.randomUUID());
    setError("");
    setNotice("");
    try {
      const result = await apiRequest<Parameters<typeof checkExpenseAction>[1]>(`/api/v1/erp/expenses/${expense.id}/payments/`, {
        method: "POST",
        body: JSON.stringify({
          amount: expense.remaining_amount,
          reference_no: references.get(expense.id),
        }),
      });
      await checkExpenseAction(apiRequest, result, expense.id, {
        amount: expense.remaining_amount, paidBefore: expense.paid_amount,
        reference: references.get(expense.id)!,
      });
      references.delete(expense.id);
      setNotice(
        `지출 #${expense.id} 잔액 ${fmtWon(expense.remaining_amount)} 지급이 확정되었습니다.`,
      );
      await loadAll(selectedVersionId);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "지급 확인에 실패했습니다.",
      );
    } finally {
      setPaying(false);
    }
  }

  return (
    <div className="space-y-6">
      {target && (
        <ApprovalSubmitModal
          targetType="expense"
          targetId={target.id}
          defaultTitle={target.title}
          apiRequest={apiRequest}
          onClose={() => setTarget(undefined)}
          onSubmitted={async () => {
            setNotice("결재 상신 및 예산 예약 완료");
            await loadAll(selectedVersionId);
          }}
        />
      )}
      <div className="hb-hero">
        <svg
          aria-hidden="true"
          width="106"
          height="66"
          viewBox="0 0 106 66"
          fill="none"
          stroke="currentColor"
          strokeWidth="2.6"
          strokeLinecap="round"
          strokeLinejoin="round"
        >
          <path d="M12 45a41 41 0 0 1 82 0" stroke="#bf825f" />
          <path d="M53 14v27M43 24h20" strokeWidth="4" />
          <path d="M53 52Q36 41 9 48L3 59Q30 54 53 63Q76 54 103 59L97 48Q70 41 53 52ZM53 52v11" />
          <path
            d="M17 52q15-3 29 3m14 0q14-6 29-3"
            stroke="#bf825f"
            strokeWidth="1.6"
          />
        </svg>
        <h1>재정 · 예산 · 지출결의</h1>
        <p>
          {currentVersion && (
            <>
              {currentVersion.fiscal_year}년 {currentVersion.title} ·{" "}
              {currentVersion.status_label}
            </>
          )}
        </p>
      </div>
      {subTab === "budget" && (
        <dl className="hb-totals" aria-label="예산 요약">
          {(
            [
              ["수입 편성", totals.income],
              ["지출 편성", totals.expense],
              ["가용 예산", totals.available],
              ["결재 예약액", totals.reserved],
              ["집행 확정액", totals.executed],
            ] as const
          ).map(([label, amount]) => (
            <div key={label}>
              <dt>{label}</dt>
              <dd>{loading || !budgets ? "—" : fmtWon(amount)}</dd>
            </div>
          ))}
        </dl>
      )}
      <section className="hb-finance bg-white border border-slate-200 p-4 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <h2 className="text-lg font-bold">예산 관리</h2>
          <div className="flex flex-wrap items-center gap-2">
            {budgets && budgets.versions.length > 0 && (
              <select
                aria-label="예산 버전"
                value={selectedVersionId ?? ""}
                onChange={(e) => {
                  const id = Number(e.target.value);
                  allocate([]);
                  setExpLineId("");
                  setSelectedVersionId(id);
                  void loadAll(id);
                }}
                className="px-3 py-2 rounded-xl border border-slate-300 text-sm"
              >
                {budgets.versions.map((v) => (
                  <option key={v.id} value={v.id}>
                    {v.fiscal_year}년 {v.title} ({v.status_label})
                  </option>
                ))}
              </select>
            )}

            {currentVersion && (
              <span
                className={`px-2.5 py-1 rounded-full text-xs font-semibold ${
                  currentVersion.status === "ACTIVE" ||
                  currentVersion.status === "APPROVED"
                    ? "bg-emerald-50 text-emerald-700"
                    : "bg-amber-50 text-amber-700"
                }`}
              >
                {currentVersion.status_label}
              </span>
            )}

            {budgets?.permissions.can_approve_budget &&
              currentVersion &&
              (currentVersion.status === "DRAFT" ||
                currentVersion.status === "REVIEW") && (
                <button
                  type="button"
                  onClick={handleApproveVersion}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-emerald-600 text-white text-sm font-medium hover:bg-emerald-700"
                >
                  <CheckCircle2 className="w-4 h-4" /> 예산 확정
                </button>
              )}

            {budgets?.permissions.can_manage_budget && (
              <label className="text-xs">이관 회계연도{" "}
                <input className="w-16 border rounded p-1" inputMode="numeric"
                  value={importYear} onChange={e => setImportYear(e.target.value)} />
              </label>
            )}
            {budgets?.permissions.can_manage_budget && (
              <label className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer">
                <Upload className="w-4 h-4" /> 예산 파일 업로드
                <input
                  type="file"
                  accept=".xlsx,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleBudgetUpload(f);
                    e.currentTarget.value = "";
                  }}
                />
              </label>
            )}

            <button
              onClick={() =>
                reportUrl && currentVersion
                  ? location.assign(reportUrl(currentVersion.fiscal_year))
                  : void exportReport(budgets?.lines || [], false).catch((e) =>
                      setError(e.message),
                    )
              }
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              <Download className="w-4 h-4" /> 집행 CSV
            </button>
            <button
              className="border rounded-xl px-3 py-2 text-sm"
              onClick={() =>
                void exportReport(budgets?.lines || [], true).catch((e) =>
                  setError(e.message),
                )
              }
            >
              집행 Excel
            </button>
          </div>
        </div>

        {extendedTerms && subTab === "donations" && (
          <details className="min-w-0 rounded-xl bg-slate-50 p-3">
            <summary className="cursor-pointer text-sm font-bold text-indigo-800">헌금 수납 · 배분 및 주간 마감</summary>
            <Suspense fallback="주간 원장 준비 중…">
              <OfferingPanel api={apiRequest} refresh={()=>setRefresh(x=>x+1)}/>
            </Suspense>
          </details>
        )}
        {extendedTerms && subTab === "budget" && (
          <details className="min-w-0 rounded-xl bg-slate-50 p-3" onToggle={e=>showPlanning(e.currentTarget.open)}>
            <summary className="cursor-pointer text-sm font-bold text-indigo-800">다년도 예산 · 대조 및 버전 관리</summary>
            {planning && <Suspense fallback="예산 화면 준비 중…"><BudgetPanel api={apiRequest} refresh={loadAll}/></Suspense>}
          </details>
        )}
        {extendedTerms && subTab==="receipts"&&<Suspense fallback="발급센터 준비 중…"><ReceiptPanel api={apiRequest}/></Suspense>}
        {extendedTerms&&subTab==="finance"&&<Suspense fallback="결산 준비 중…"><FinancePanel api={apiRequest}/></Suspense>}
        {subTab !== "payments" && subTab !== "receipts" && subTab!=="finance" && (
          <Tools
            extendedTerms={extendedTerms}
            batchYear={batchYear}
            key={String(selectedVersionId) + currentVersion?.status}
            draft={
              currentVersion?.status === "DRAFT" ? currentVersion : undefined
            }
            clearBatch={() => setBatch(undefined)}
            batch={batch}
            lines={budgets?.lines || []}
            tab={subTab}
            api={apiRequest}
            finance={!!budgets?.permissions.can_manage_budget}
            done={async (id) => {
              setRefresh((x) => x + 1);
              await loadAll(id || selectedVersionId);
            }}
          />
        )}
        {error && (
          <div className="p-3 rounded-xl bg-rose-50 text-rose-700 text-sm">
            {error}
          </div>
        )}
        {notice && (
          <div className="p-3 rounded-xl bg-emerald-50 text-emerald-700 text-sm">
            {notice}
          </div>
        )}

        <div className="flex flex-wrap gap-2 border-b border-slate-200 pb-3">
          {(
            [
              ["budget", "예산 · 지출결의"],
              ...(paymentsPort ? ([["payments", "지급 대기함"]] as const) : []),
              ["recurring", "정기지출 (ERP-04)"],
              ["donations", "헌금 · 지정기금 (ERP-05)"],
              ...(extendedTerms?([["receipts","기부금영수증 발급센터"]] as const):[]),
              ["accounting", "복식부기 · 은행대사 (ERP-06)"],
              ...(extendedTerms?([["finance","결산 및 보고서"]] as const):[]),
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              aria-pressed={subTab === key}
              type="button"
              onClick={() => {
                setError("");
                setSubTab(key);
              }}
              className={`px-3 py-1.5 rounded-xl text-sm font-medium ${
                subTab === key
                  ? "bg-indigo-600 text-white"
                  : "bg-slate-100 text-slate-600 hover:bg-slate-200"
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        {subTab === "payments" && paymentsPort && (
          <PaymentQueue
            api={paymentsPort}
            onPaid={() => {
              setRefresh((x) => x + 1);
              void loadAll(selectedVersionId);
            }}
          />
        )}

        {subTab === "recurring" && (
          <div className="space-y-2">
            {schedules.length === 0 ? (
              <p className="text-sm text-slate-400 py-6 text-center">
                등록된 정기지출 계약이 없습니다.
              </p>
            ) : (
              schedules.map((s) => (
                <div
                  key={s.id}
                  className="p-3 rounded-xl border border-slate-200 flex items-center justify-between text-sm"
                >
                  <div>
                    <div className="font-semibold text-slate-900">
                      {s.title} ({s.cycle_label})
                    </div>
                    <div className="text-xs text-slate-500">
                      {s.vendor_name || "수취처 미지정"} · {s.start_date} ~{" "}
                      {s.end_date || "무기한"}
                      {s.occurrences?.map((o) => (
                        <div key={o.occurrence_date}>
                          {o.occurrence_date} · {o.status_label}
                        </div>
                      ))}
                    </div>
                  </div>
                  <div className="font-bold text-slate-900">
                    {fmtWon(s.expected_amount)}
                  </div>
                </div>
              ))
            )}
          </div>
        )}

        {subTab === "donations" && (!extendedTerms || budgets?.permissions.can_manage_budget) && (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="space-y-2">
              <h3 className="font-semibold text-sm text-slate-700">
                지정기금 원장
              </h3>
              {funds.length === 0 ? (
                <p className="text-sm text-slate-400 py-4">
                  등록된 기금이 없습니다.
                </p>
              ) : (
                funds.map((f) => (
                  <div
                    key={f.id}
                    className="p-3 rounded-xl bg-slate-50 border border-slate-200 text-sm"
                  >
                    <div className="font-semibold">{f.name}</div>
                    <div className="text-xs text-slate-600">
                      기초 {fmtWon(f.opening_balance)} + 유입 {fmtWon(f.inflow)}{" "}
                      − 지출 {fmtWon(f.outflow)} ={" "}
                      <strong>{fmtWon(f.ending_balance)}</strong>
                    </div>
                  </div>
                ))
              )}
            </div>
            <div className="space-y-2">
              <h3 className="font-semibold text-sm text-slate-700">
                최근 헌금 내역
              </h3>
              {donations.length === 0 ? (
                <p className="text-sm text-slate-400 py-4">
                  조회 가능한 헌금 내역이 없습니다.
                </p>
              ) : (
                donations.map((d) => (
                  <div
                    key={d.id}
                    className="p-3 rounded-xl border border-slate-200 flex items-center justify-between text-sm"
                  >
                    <div>
                      <span className="font-medium">{d.donor_display}</span>{" "}
                      <span className="text-xs text-slate-500">
                        ({d.donated_date})
                      </span>
                    </div>
                    <span className="font-semibold text-indigo-700">
                      {fmtWon(d.total_amount)}
                    </span>
                  </div>
                ))
              )}
            </div>
          </div>
        )}

        {subTab === "accounting" && (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="space-y-2">
              <h3 className="font-semibold text-sm text-slate-700">
                복식부기 전표
              </h3>
              {journalEntries.length === 0 ? (
                <p className="text-sm text-slate-400 py-4">
                  등록된 회계 전표가 없습니다.
                </p>
              ) : (
                journalEntries.map((j) => (
                  <div
                    key={j.id}
                    className="p-3 rounded-xl border border-slate-200 flex items-center justify-between text-sm"
                  >
                    <div>
                      <div className="font-semibold">
                        {j.entry_no} · {j.description}
                      </div>
                      <div className="text-xs text-slate-500">
                        {j.entry_date} · {j.status_label}
                      </div>
                    </div>
                    <span className="font-semibold">
                      {fmtWon(j.total_debit)}
                    </span>
                  </div>
                ))
              )}
            </div>
            <div className="space-y-2">
              <h3 className="font-semibold text-sm text-slate-700">
                은행 거래 대사
              </h3>
              {bankTxs.length === 0 ? (
                <p className="text-sm text-slate-400 py-4">
                  등록된 은행 거래가 없습니다.
                </p>
              ) : (
                bankTxs.map((t) => (
                  <div
                    key={t.id}
                    className="p-3 rounded-xl border border-slate-200 flex items-center justify-between text-sm"
                  >
                    <div>
                      <div className="font-medium">
                        {t.counterparty || t.external_key}
                      </div>
                      <div className="text-xs text-slate-500">
                        {t.tx_date} · {t.status_label}
                      </div>
                    </div>
                    <span className="font-semibold">{fmtWon(t.amount)}</span>
                  </div>
                ))
              )}
            </div>
          </div>
        )}

        {subTab === "budget" && (
          <>
            <div className="overflow-x-auto">
              <table className="w-full text-sm border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 text-left text-slate-500">
                    <th className="py-2 pr-3">구분</th>
                    <th className="py-2 pr-3">분류</th>
                    <th className="py-2 pr-3">항목명</th>
                    <th className="py-2 pr-3 text-right">편성액</th>
                    <th className="py-2 pr-3 text-right">예약액</th>
                    <th className="py-2 pr-3 text-right">집행액</th>
                    <th className="py-2 text-right">가용액</th>
                  </tr>
                </thead>
                <tbody>
                  {loading ? (
                    <tr>
                      <td
                        colSpan={7}
                        className="py-6 text-center text-slate-400"
                      >
                        불러오는 중...
                      </td>
                    </tr>
                  ) : !budgets || budgets.lines.length === 0 ? (
                    <tr>
                      <td
                        colSpan={7}
                        className="py-6 text-center text-slate-400"
                      >
                        등록된 예산 항목이 없습니다.
                      </td>
                    </tr>
                  ) : (
                    budgets.lines.map((line) => (
                      <tr key={line.id} className="border-b border-slate-100">
                        <td className="py-2 pr-3">
                          <span
                            className={`px-2 py-0.5 rounded text-xs font-medium ${
                              line.direction === "INCOME"
                                ? "bg-sky-50 text-sky-700"
                                : "bg-slate-100 text-slate-700"
                            }`}
                          >
                            {line.direction === "INCOME" ? "수입" : "지출"}
                          </span>
                        </td>
                        <td className="py-2 pr-3 text-slate-600">
                          {line.category_name}
                        </td>
                        <td className="py-2 pr-3 font-medium text-slate-900">
                          {line.item_name}
                        </td>
                        <td className="py-2 pr-3 text-right tabular-nums">
                          {fmtWon(line.amount)}
                        </td>
                        <td className="py-2 pr-3 text-right tabular-nums text-amber-700">
                          {fmtWon(line.reserved_amount)}
                        </td>
                        <td className="py-2 pr-3 text-right tabular-nums text-indigo-700">
                          {fmtWon(line.executed_amount)}
                        </td>
                        <td className="py-2 text-right tabular-nums font-semibold text-emerald-700">
                          {fmtWon(line.available_amount)}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>

      <section className="hb-finance bg-white border border-slate-200 p-4 sm:p-6 space-y-4">
        <h2 id="expense" className="text-lg font-bold">
          지출결의 · 전자결재 연동 · 지급 확인
        </h2>

        {budgets?.permissions.can_create_expense &&
          currentVersion &&
          (currentVersion.status === "ACTIVE" ||
            currentVersion.status === "APPROVED") && (
            <form
              onSubmit={handleCreateExpense}
              className="p-4 rounded-xl bg-slate-50 border border-slate-200 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3"
            >
              <input
                required
                value={expTitle}
                onChange={(e) => setExpTitle(e.target.value)}
                placeholder="지출 건명 *"
                className="px-3 py-2 rounded-lg border border-slate-300 bg-white text-sm"
              />
              <select
                required
                value={expLineId}
                onChange={(e) => setExpLineId(e.target.value)}
                className="px-3 py-2 rounded-lg border border-slate-300 bg-white text-sm"
              >
                <option value="">예산 항목 선택 *</option>
                {expenseLines.map((l) => (
                  <option key={l.id} value={l.id}>
                    {l.category_name} / {l.item_name} (가용{" "}
                    {fmtWon(l.available_amount)})
                  </option>
                ))}
              </select>
              <input
                required
                type="text"
                inputMode="numeric"
                value={expAmount}
                onChange={(e) => setExpAmount(e.target.value)}
                placeholder="신청 금액(원) *"
                className="px-3 py-2 rounded-lg border border-slate-300 bg-white text-sm"
              />
              <input
                value={expMemo}
                onChange={(e) => setExpMemo(e.target.value)}
                placeholder="세부 내역"
                className="px-3 py-2 rounded-lg border border-slate-300 bg-white text-sm"
              />
              <button
                disabled={creating}
                type="submit"
                className="inline-flex items-center justify-center gap-1 px-3 py-2 rounded-lg bg-indigo-600 text-white text-sm font-medium hover:bg-indigo-700"
              >
                <Plus className="w-4 h-4" /> 지출 초안 작성
              </button>
              <div className="col-span-full flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  className="text-indigo-700 font-bold"
                  disabled={
                    !expLineId ||
                    !entered || creating
                  }
                  onClick={() => {
                    allocate([
                      ...allocations,
                      {
                        budget_line_id: +expLineId,
                        amount: entered,
                        memo: expMemo,
                      },
                    ]);
                    setExpAmount("");
                    setExpMemo("");
                  }}
                >
                  + 다른 과목 배분
                </button>
                {allocations.map((l, i) => (
                  <button
                    type="button"
                    key={i}
                    title="배분 삭제"
                    onClick={() =>
                      allocate(allocations.filter((_, j) => i !== j))
                    }
                  >
                    {
                      expenseLines.find((x) => x.id === l.budget_line_id)
                        ?.item_name
                    }{" "}
                    · {fmtWon(l.amount)} ×
                  </button>
                ))}
                {allocations.length > 0 && (
                  <b>
                    합계{" "}
                    {fmtWon(
                      allocations.reduce((n, l) => n + l.amount, entered),
                    )}
                  </b>
                )}
              </div>
            </form>
          )}

        <div className="space-y-2">
          {expenses.length === 0 ? (
            <p className="text-sm text-slate-400 py-4 text-center">
              등록된 지출 신청이 없습니다.
            </p>
          ) : (
            expenses.map((exp) => (
              <div
                key={exp.id}
                className="p-4 rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-3 text-sm"
              >
                <div>
                  <div className="font-semibold text-slate-900">
                    #{exp.id} {exp.title}{" "}
                    <span className="ml-2 px-2 py-0.5 rounded-full text-xs bg-slate-100 text-slate-700">
                      {exp.status_label}
                    </span>
                  </div>
                  <div className="text-xs text-slate-500 mt-0.5">
                    신청액 {fmtWon(exp.total_amount)} · 지급액{" "}
                    {fmtWon(exp.paid_amount)} · 잔액{" "}
                    {fmtWon(exp.remaining_amount)}
                    {exp.approval_document_id &&
                      exp.can_view_document !== false && (
                        <>
                          {" "}
                          ·{" "}
                          <a
                            href={`/approvals/${exp.approval_document_id}/`}
                            className="text-indigo-600 hover:underline"
                          >
                            결재문서 #{exp.approval_document_id} (
                            {exp.approval_status})
                          </a>
                        </>
                      )}
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  {exp.status === "DRAFT" && (
                    <button
                      type="button"
                      onClick={() => setTarget(exp)}
                      className="px-3 py-1.5 rounded-lg bg-indigo-600 text-white text-xs font-medium hover:bg-indigo-700"
                    >
                      결재 상신 및 예산 예약
                    </button>
                  )}
                  {budgets?.permissions.can_confirm_payment &&
                    (exp.status === "APPROVED" ||
                      exp.status === "PARTIALLY_PAID") &&
                    exp.remaining_amount > 0 && (
                      <button
                        type="button"
                        disabled={paying}
                        onClick={() => paymentsPort && "confirmReviewed" in paymentsPort
                          ? setSubTab("payments") : void handleConfirmPayment(exp)}
                        className="px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700"
                      >
                        잔액 지급 확인 ({fmtWon(exp.remaining_amount)})
                      </button>
                    )}
                </div>
              </div>
            ))
          )}
        </div>
      </section>
    </div>
  );
}
