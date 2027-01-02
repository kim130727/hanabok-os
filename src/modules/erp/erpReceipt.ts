import type { RequestApi } from "./workspace";

type Receipt = {
  ok?: boolean;
  success?: boolean;
  status?: string;
  error?: unknown;
  id?: number;
  approval_document_id?: number;
  approval_document?: { id: number };
  expense?: Expense;
  expenses?: Expense[];
  payment?: { expenseId?: number; amount?: number; reference?: string };
};
type Expense = {
  id: number;
  status: string;
  total_amount: number;
  paid_amount: number;
  approval_document_id?: number | null;
};

function checked(value: Receipt) {
  const status = String(value?.status ?? "").toUpperCase();
  if (status === "UNSUPPORTED") {
    throw Object.assign(new Error("지원하지 않는 요청입니다."), { code: "UNSUPPORTED" });
  }
  if (!value || value.ok === false || value.success === false || value.error ||
      ["FAILED", "FAILURE", "ERROR", "REJECTED"].includes(status)) {
    throw new Error("처리에 실패했습니다. 문서 상태를 확인하세요.");
  }
  return value;
}

export function approvalId(value: Receipt, direct = false) {
  checked(value);
  const id = direct ? value.id : value.approval_document?.id ??
    value.approval_document_id ?? value.expense?.approval_document_id;
  if (!id || !Number.isSafeInteger(id) || id < 1) throw new Error("결재 문서 ID를 확인할 수 없습니다.");
  return id;
}

export function checkDraft(value: Receipt, total: number, previous: number[]) {
  checked(value);
  const draft = value.expense ?? value.expenses?.find(e => !previous.includes(e.id));
  if (!draft || !Number.isSafeInteger(draft.id) || draft.id <= 0 || previous.includes(draft.id) ||
      draft.status !== "DRAFT" || draft.total_amount !== total || draft.paid_amount !== 0) {
    throw new Error("새 지출 초안과 신청 금액을 확인할 수 없습니다. 목록을 다시 확인하세요.");
  }
}

// Older hosts acknowledge submit/payment with {}. Confirm the exact resource before reporting success.
export async function checkExpenseAction(api: RequestApi, result: Receipt, id: number,
  payment?: { amount: number; reference: string; paidBefore: number }) {
  checked(result);
  if (result.expense && result.expense.id !== id) throw new Error("지출 ID가 다릅니다.");
  if (!payment && (result.approval_document || result.approval_document_id)) {
    approvalId(result);
    return;
  }
  if (payment && result.payment && (result.payment.expenseId !== id ||
      result.payment.amount !== payment.amount || result.payment.reference !== payment.reference)) {
    throw new Error("지급 참조번호와 대상을 확인하세요.");
  }
  const expense = result.expense ??
    (await api<{expenses: Expense[]}>("/api/v1/erp/expenses/")).expenses.find(e => e.id === id);
  if (payment) {
    if (expense?.status !== "PAID" || expense.paid_amount !== payment.paidBefore + payment.amount) {
      throw new Error("지급 결과를 확인할 수 없습니다. 재시도 전에 지급 내역을 확인하세요.");
    }
  } else {
    if (!expense || expense.status !== "SUBMITTED") throw new Error("상신 상태를 확인할 수 없습니다.");
    approvalId({expense});
  }
}
