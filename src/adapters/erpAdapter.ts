import { approvalNumber, localSettlement, verifySettlement } from "./erpSettlement";
import { assertLocalChurch } from "../local/localWorkspaceStore";
import { expenseAmounts, won } from "../modules/erp/expenseAmounts";
import {
  collection,
  addDoc,
  getDocs,
  serverTimestamp,
} from "firebase/firestore";
import type { User } from "firebase/auth";
import { loadLocalWorkspace, updateLocalWorkspace } from "../local/localWorkspaceStore";
import type { Payable, PaymentsPort } from "../modules/contracts/v1/ports";
import { tenantCollectionPath, type TenantFirebaseBundle } from "../tenant/firebasePool";
import type { ChurchTenantConfig } from "../tenant/types";

export type ErpApiRequest = <T>(path: string, init?: RequestInit) => Promise<T>;

export function enqueueDemoPayable(input: {
  title: string;
  departmentName: string;
  amount: number;
  approvalDocumentId?: number;
}): Payable {
  let created!: Payable;
  updateLocalWorkspace((ws) => {
    const maxId = ws.erp.payables.reduce((m, p) => Math.max(m, p.id), 510);
    const id = maxId + 1;
    created = {
      id,
      title: input.title,
      department_name: input.departmentName,
      approval_document_id: input.approvalDocumentId ?? 9000 + id,
      status: "APPROVED",
      total_amount: input.amount,
      paid_amount: 0,
      remaining_amount: input.amount,
    };
    ws.erp.payables.unshift(created);
  });
  return created;
}

export function createTenantPaymentsPort(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
  getIdToken: () => Promise<string | null>,
): PaymentsPort {
  const isLocal = Boolean(tenant.isDemo);
  const colExpenses = tenantCollectionPath(tenant, "expenses");
  const expenseDocIdByNumericId = new Map<number, {docId:string; balance:number}>();
  const failIfWrongChurch = () => {
    if (isLocal) assertLocalChurch(tenant.id);
    if (firebase && firebase.tenantId !== tenant.id) throw new Error("다른 교회의 지급 대상입니다.");
  };

  return {
    async queue(page = 1) {
      failIfWrongChurch();
      const pageSize = 25;
      if (isLocal) {
        const ws = loadLocalWorkspace();
        const pending = ws.erp.payables.filter((p) => p.remaining_amount > 0);
        const start = (Math.max(1, page) - 1) * pageSize;
        const items = structuredClone(pending.slice(start, start + pageSize));
        const remaining_total = pending.reduce((sum, p) => sum + p.remaining_amount, 0);
        return { count: pending.length, remaining_total, items };
      }

      if (!firebase) {
        return { count: 0, remaining_total: 0, items: [] };
      }

      const snap = await getDocs(collection(firebase.db, colExpenses));
      const all: Payable[] = [];
      const ids = new Map<number, string>();
      expenseDocIdByNumericId.clear();

      snap.forEach((d) => {
        const raw = d.data();
        const status = String(raw.status ?? "");
        if (status !== "PAYMENT_PENDING" && status !== "PARTIALLY_PAID" && status !== "APPROVED") {
          return;
        }
        const total = Number(raw.amount ?? 0);
        const paid = Number(raw.paidAmount ?? 0);
        const remaining = Math.max(0, total - paid);
        if (remaining <= 0) return;

        const numericId = Number(raw.numericId);
        if (!Number.isSafeInteger(numericId) || numericId <= 0 || ids.has(numericId) ||
            raw.id !== d.id || raw.churchId !== tenant.id || raw.approvalStatus !== "APPROVED") {
          throw new Error("지급 대상과 결재 상태를 확인할 수 없습니다.");
        }
        ids.set(numericId, d.id);
        all.push({
          id: numericId,
          title: String(raw.title ?? "지출결의"),
          department_name: String(raw.departmentName ?? raw.departmentId ?? "공통"),
          approval_document_id: approvalNumber(raw),
          status: paid > 0 ? "PARTIALLY_PAID" : "APPROVED",
          total_amount: total,
          paid_amount: paid,
          remaining_amount: remaining,
        });
      });

      const start = (Math.max(1, page) - 1) * pageSize;
      const items = all.slice(start, start + pageSize);
      for (const item of items) expenseDocIdByNumericId.set(item.id, {docId:ids.get(item.id)!, balance:item.remaining_amount});
      const remaining_total = all.reduce((sum, p) => sum + p.remaining_amount, 0);
      return { count: all.length, remaining_total, items };
    },

    async confirm(expenseId: number, amount: number, reference: string): Promise<void> {
      failIfWrongChurch();
      if (!Number.isSafeInteger(expenseId) || expenseId <= 0) throw new Error("지출 ID 오류");
      if (typeof amount !== "number") throw new Error("지급 금액 오류");
      won(amount);
      reference = reference.trim();
      if (!reference) throw new Error("지급 참조번호가 필요합니다.");
      if (isLocal) {
        updateLocalWorkspace((ws) => {
          const target = ws.erp.payables.find((p) => p.id === expenseId);
          if (!target) throw new Error("지급대기 건을 찾을 수 없습니다.");
          if (ws.erp.paymentReferences?.includes(reference)) throw new Error("중복 지급 참조번호입니다.");
          if (!["APPROVED", "PARTIALLY_PAID"].includes(target.status)) throw new Error("지급대기 상태가 아닙니다.");
          const expense = localSettlement(ws, target, amount);
          (ws.erp.paymentReferences ??= []).push(reference);
          target.paid_amount += amount;
          target.remaining_amount -= amount;
          if (expense) {
            expense.paid_amount = target.paid_amount;
            expense.remaining_amount = target.remaining_amount;
            expense.status = target.remaining_amount ? "PARTIALLY_PAID" : "PAID";
            expense.status_label = target.remaining_amount ? "부분 지급" : "지급완료";
          }
          if (target.remaining_amount > 0) {
            target.status = "PARTIALLY_PAID";
          }
        });
        return;
      }

      const target = expenseDocIdByNumericId.get(expenseId);
      if (!target || target.balance !== amount) throw new Error("지급 대상과 잔액을 다시 조회하세요.");
      const token = await getIdToken();
      if (!token) throw new Error("로그인이 필요합니다.");
      if (target !== expenseDocIdByNumericId.get(expenseId)) throw new Error("지급 대상을 다시 조회하세요.");
      // Consume before dispatch. Ambiguous receipts require a fresh queue read.
      expenseDocIdByNumericId.delete(expenseId);
      const {docId} = target;
      const res = await fetch(
        `/api/churches/${encodeURIComponent(tenant.id)}/erp/payments/${encodeURIComponent(docId)}/confirm`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            Authorization: `Bearer ${token}`,
          },
          body: JSON.stringify({ amount, reference }),
        },
      );
      await verifySettlement(res, docId, tenant.id);
    },
  };
}

export function createTenantErpApiRequest(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
  user: User | null,
): ErpApiRequest {
  const year = new Date().getFullYear();
  const isLocal = Boolean(tenant.isDemo);
  let nextExpenseId = 600;
  const colExpenses = tenantCollectionPath(tenant, "expenses");
  const colBudgets = tenantCollectionPath(tenant, "budgets");

  return async function apiRequest<T>(path: string, init?: RequestInit): Promise<T> {
    if (isLocal) assertLocalChurch(tenant.id);
    if (firebase && firebase.tenantId !== tenant.id) throw new Error("다른 교회의 재정 요청입니다.");
    const method = (init?.method ?? "GET").toUpperCase();

    const route = path.split("?")[0].replace(/\/$/, "");
    const base = "/api/v1/erp";
    if (route === base + "/budgets" && method === "GET") {
      if (isLocal) {
        const ws = loadLocalWorkspace();
        return {
          permissions: {
            can_manage_budget: true,
            can_approve_budget: true,
            can_create_expense: true,
            can_confirm_payment: false,
          },
          fiscal_years: [{ id: 1, year, status: "ACTIVE" }],
          versions: [
            {
              id: 1,
              fiscal_year: year,
              version_no: 1,
              title: `${year}년 본예산 (${ws.workspaceName})`,
              status: "APPROVED",
              status_label: "승인됨",
              approved_at: ws.savedAt,
            },
          ],
          selected_version_id: 1,
          lines: structuredClone(ws.erp.budgetLines),
        } as T;
      }

      const loadedLines: Array<Record<string, unknown>> = [];
      if (firebase) {
        const snap = await getDocs(collection(firebase.db, colBudgets));
        let seq = 1;
        snap.forEach((d) => {
          const raw = d.data();
          loadedLines.push({
            id: Number(raw.numericId ?? seq++),
            department_id: Number(raw.departmentNumericId ?? 1),
            item_id: Number(raw.itemId ?? seq),
            item_code: String(raw.itemCode ?? d.id),
            item_name: String(raw.itemName ?? raw.title ?? "예산 항목"),
            direction: "EXPENSE",
            category_name: String(raw.categoryName ?? "일반"),
            department_name: String(raw.departmentName ?? "공통"),
            amount: Number(raw.amount ?? 0),
            approved_amount: Number(raw.approvedAmount ?? raw.amount ?? 0),
            reserved_amount: Number(raw.reservedAmount ?? 0),
            executed_amount: Number(raw.executedAmount ?? 0),
            available_amount:
              Number(raw.approvedAmount ?? raw.amount ?? 0) -
              Number(raw.reservedAmount ?? 0) -
              Number(raw.executedAmount ?? 0),
            basis_note: String(raw.basisNote ?? ""),
          });
        });
      }
      return {
        permissions: {
          can_manage_budget: false,
          can_approve_budget: false,
          can_create_expense: true,
          can_confirm_payment: false,
        },
        fiscal_years: [{ id: 1, year, status: "ACTIVE" }],
        versions: [
          {
            id: 1,
            fiscal_year: year,
            version_no: 1,
            title: `${year}년 본예산 (${tenant.name})`,
            status: "APPROVED",
            status_label: "승인됨",
            approved_at: new Date().toISOString(),
          },
        ],
        selected_version_id: 1,
        lines: loadedLines,
      } as T;
    }

    if (route === base + "/expenses" && method === "GET") {
      if (isLocal) {
        return { expenses: structuredClone(loadLocalWorkspace().erp.expenses) } as T;
      }
      const loaded: Array<Record<string, unknown>> = [];
      if (firebase) {
        const snap = await getDocs(collection(firebase.db, colExpenses));
        snap.forEach((d) => {
          const raw = d.data();
          loaded.push({
            id: Number(raw.numericId ?? d.id) || ++nextExpenseId,
            fiscal_year: Number(raw.fiscalYear ?? year),
            title: String(raw.title ?? "지출 신청"),
            lines: raw.lines ?? [],
            total_amount: Number(raw.amount ?? 0),
            paid_amount: Number(raw.paidAmount ?? 0),
            remaining_amount: Number(raw.amount ?? 0) - Number(raw.paidAmount ?? 0),
            status: String(raw.status ?? "DRAFT"),
            status_label: String(raw.statusLabel ?? raw.status ?? "작성중"),
            approval_document_id:
              typeof raw.approvalNumericId === "number" ? raw.approvalNumericId : null,
            approval_status:
              typeof raw.approvalStatus === "string" ? raw.approvalStatus : null,
            can_view_document: true,
          });
        });
      }
      return { expenses: loaded } as T;
    }

    if (route === base + "/expenses" && method === "POST") {
      const body = init?.body ? JSON.parse(String(init.body)) : {};
      if (!isLocal && (!firebase || !user)) throw new Error("로그인과 교회 연결이 필요합니다.");
      const { total, lines } = expenseAmounts(body);
      // Re-opening the adapter must not overwrite a previous draft.
      const id = isLocal
        ? loadLocalWorkspace().erp.expenses.reduce((n, e) => Math.max(n, e.id), 600) + 1
        : Date.now() * 4096 + crypto.getRandomValues(new Uint16Array(1))[0] % 4096;
      const created = {
        id,
        ...(Number.isSafeInteger(body.department_id) ? {department_id:body.department_id} : {}),
        ...(Number.isSafeInteger(body.budget_version_id) ? {budget_version_id:body.budget_version_id} : {}),
        lines,
        fiscal_year: year,
        title: String(body.title ?? "새 지출 신청"),
        total_amount: total,
        paid_amount: 0,
        remaining_amount: total,
        status: "DRAFT",
        status_label: "작성됨",
        approval_document_id: null,
        approval_status: null,
        can_view_document: true,
      };
      if (isLocal) {
        updateLocalWorkspace((ws) => {
          ws.erp.expenses.unshift(created);
        });
      } else if (firebase && user) {
        await addDoc(collection(firebase.db, colExpenses), {
          lines,
          numericId: id,
          fiscalYear: year,
          title: created.title,
          amount: total,
          paidAmount: 0,
          status: "DRAFT",
          requesterUid: user.uid,
          updatedAt: serverTimestamp(),
        });
      }
      return { expense: structuredClone(created) } as T;
    }

    const payment = /^\/api\/v1\/erp\/expenses\/([^/]+)\/payments$/.exec(route);
    if (method === "POST" && payment) {
      const id = Number(payment[1]);
      if (!/^[1-9]\d*$/.test(payment[1]) || !Number.isSafeInteger(id)) throw new Error("지출 ID 오류");
      if (!isLocal && (!firebase || !user)) throw new Error("지급 권한을 확인할 수 없습니다.");
      if (isLocal && !loadLocalWorkspace().erp.expenses.some(e => e.id === id)) {
        throw new Error("지급 대상 지출을 찾을 수 없습니다.");
      }
      throw Object.assign(new Error("이 경로는 지급을 지원하지 않습니다. 지급 대기 목록을 이용하세요."), {code: "UNSUPPORTED"});
    }
    throw Object.assign(new Error("이 환경에서 지원하지 않는 ERP 또는 전자결재 요청입니다."), {code: "UNSUPPORTED"});
  };
}
