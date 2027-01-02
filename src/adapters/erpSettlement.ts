import { expenseAmounts } from "../modules/erp/expenseAmounts";
import type { LocalWorkspaceData } from "../local/localWorkspaceStore";
import type { Payable } from "../modules/contracts/v1/ports";

// The numeric ERP contract must not substitute an expense key for an approval key.
export function approvalNumber(raw: Record<string, unknown>) {
  const value = raw.approvalNumericId;
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value <= 0)
    throw Object.assign(new Error("결재 문서 번호를 확인할 수 없습니다."), {
      code: "UNSUPPORTED",
    });
  return value;
}
export async function verifySettlement(
  response: Response,
  id: string,
  church: string,
) {
  const data = await response.json().catch(() => null);
  const e = data?.expense;
  if (
    !response.ok ||
    data?.ok === false ||
    data?.success === false ||
    data?.error ||
    (data?.status && !["SUCCEEDED", "OK"].includes(String(data.status).toUpperCase())) ||
    e?.status !== "PAID" ||
    e.id !== id ||
    e.churchId !== church ||
    e.approvalStatus !== "APPROVED" ||
    !Number.isSafeInteger(e.paidAmount) ||
    e.paidAmount <= 0 ||
    e.paidAmount !== e.amount
  ) {
    throw new Error(
      "지급 결과와 대상을 확인할 수 없습니다. 재요청 전에 지급 내역을 확인하세요.",
    );
  }
}

// Local only. Validate the complete plan before changing a reservation. As in ERP
// settle(), previously paid amounts consume the earliest allocations first.
export function localSettlement(
  ws: LocalWorkspaceData,
  target: Payable,
  amount: number,
) {
  const matches = ws.erp.expenses.filter((e) => e.id === target.id);
  const [expense] = matches;
  if (
    matches.length > 1 ||
    ws.erp.payables.filter((p) => p.id === target.id).length !== 1 ||
    !Number.isSafeInteger(target.approval_document_id) ||
    target.approval_document_id <= 0 ||
    !Number.isSafeInteger(target.total_amount) ||
    !Number.isSafeInteger(target.paid_amount) ||
    target.paid_amount < 0 ||
    target.remaining_amount !== target.total_amount - target.paid_amount ||
    target.remaining_amount < amount
  )
    throw new Error("지급 대상과 잔액을 확인하세요.");
  if (!expense) {
    // The manual demo inbox queues approved requests without creating expense drafts.
    const docs = ws.approvals.filter(
      (a) => a.erpPaymentExpenseId === String(target.id),
    );
    if (
      docs.length !== 1 ||
      docs[0].status !== "APPROVED" ||
      docs[0].docType !== "EXPENSE" ||
      docs[0].amount !== target.total_amount
    )
      throw new Error("승인된 지급 대상이 없습니다.");
    return;
  }
  if (
    expense.status !== target.status ||
    expense.approval_document_id !== target.approval_document_id ||
    expense.approval_status !== "APPROVED" ||
    expense.total_amount !== target.total_amount ||
    expense.paid_amount !== target.paid_amount ||
    expense.remaining_amount !== target.remaining_amount
  )
    throw new Error("지급 대상의 결재 상태 또는 잔액을 확인하세요.");
  // Legacy manual entries have no line mapping. Never infer a budget from a name.
  if (expense.lines === undefined) return expense;
  const { lines } = expenseAmounts({
    lines: expense.lines,
    total_amount: expense.total_amount,
  });
  const changes = new Map<number, number>();
  let skip = expense.paid_amount,
    left = amount;
  for (const l of lines) {
    const used = Math.min(skip, l.amount);
    skip -= used;
    const portion = Math.min(left, l.amount - used);
    left -= portion;
    if (portion)
      changes.set(
        l.budget_line_id,
        (changes.get(l.budget_line_id) ?? 0) + portion,
      );
  }
  if (left || skip || expense.fiscal_year !== new Date().getFullYear())
    throw new Error("예약 회기 및 배분액을 확인하세요.");
  const plan = Array.from(changes, ([id, part]) => {
    const candidates = ws.erp.budgetLines.filter((l) => l.id === id);
    const [line] = candidates;
    if (
      candidates.length !== 1 ||
      line.direction !== "EXPENSE" ||
      line.department_id !== expense.department_id ||
      !Number.isSafeInteger(line.reserved_amount) ||
      line.reserved_amount < part ||
      line.executed_amount < 0 ||
      !Number.isSafeInteger(line.executed_amount + part) ||
      line.approved_amount - line.reserved_amount - line.executed_amount !==
        line.available_amount
    )
      throw new Error("예약 원장 불일치");
    return { line, part };
  });
  for (const { line, part } of plan) {
    line.reserved_amount -= part;
    line.executed_amount += part;
  }
  return expense;
}
