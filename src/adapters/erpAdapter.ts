import {
  collection,
  doc,
  getDocs,
  serverTimestamp,
  setDoc,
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
  const expenseDocIdByNumericId = new Map<number, string>();

  return {
    async queue(page = 1) {
      const pageSize = 25;
      if (isLocal) {
        const ws = loadLocalWorkspace();
        const pending = ws.erp.payables.filter((p) => p.remaining_amount > 0);
        const start = (Math.max(1, page) - 1) * pageSize;
        const items = pending.slice(start, start + pageSize);
        const remaining_total = pending.reduce((sum, p) => sum + p.remaining_amount, 0);
        return { count: pending.length, remaining_total, items };
      }

      if (!firebase) {
        return { count: 0, remaining_total: 0, items: [] };
      }

      const snap = await getDocs(collection(firebase.db, colExpenses));
      const all: Payable[] = [];
      let seq = 1;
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

        const numericId = Number(raw.numericId ?? seq++);
        expenseDocIdByNumericId.set(numericId, d.id);
        all.push({
          id: numericId,
          title: String(raw.title ?? "지출결의"),
          department_name: String(raw.departmentName ?? raw.departmentId ?? "공통"),
          approval_document_id: Number(raw.approvalNumericId ?? numericId),
          status: paid > 0 ? "PARTIALLY_PAID" : "APPROVED",
          total_amount: total,
          paid_amount: paid,
          remaining_amount: remaining,
        });
      });

      const start = (Math.max(1, page) - 1) * pageSize;
      const items = all.slice(start, start + pageSize);
      const remaining_total = all.reduce((sum, p) => sum + p.remaining_amount, 0);
      return { count: all.length, remaining_total, items };
    },

    async confirm(expenseId: number, amount: number, reference: string): Promise<void> {
      if (isLocal) {
        updateLocalWorkspace((ws) => {
          const target = ws.erp.payables.find((p) => p.id === expenseId);
          if (!target) throw new Error("지급대기 건을 찾을 수 없습니다.");
          if (amount > target.remaining_amount) throw new Error("잔액을 초과할 수 없습니다.");
          target.paid_amount += amount;
          target.remaining_amount -= amount;
          if (target.remaining_amount > 0) {
            target.status = "PARTIALLY_PAID";
          }
        });
        return;
      }

      const token = await getIdToken();
      if (!token) throw new Error("로그인이 필요합니다.");
      const docId = expenseDocIdByNumericId.get(expenseId) ?? String(expenseId);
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
      const data = (await res.json().catch(() => ({}))) as { error?: string };
      if (!res.ok) {
        throw new Error(data.error ?? `지급 확정 실패 (HTTP ${res.status})`);
      }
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
    const method = (init?.method ?? "GET").toUpperCase();

    if (path.includes("/budgets")) {
      if (isLocal) {
        const ws = loadLocalWorkspace();
        return {
          permissions: {
            can_manage_budget: true,
            can_approve_budget: true,
            can_create_expense: true,
            can_confirm_payment: true,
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
          lines: ws.erp.budgetLines,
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

    if (path.includes("/expenses") && method === "GET") {
      if (isLocal) {
        return { expenses: loadLocalWorkspace().erp.expenses } as T;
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

    if (path.includes("/expenses") && method === "POST") {
      const body = init?.body ? JSON.parse(String(init.body)) : {};
      const id = ++nextExpenseId;
      const total = Number(body.total_amount ?? body.amount ?? 0);
      const created = {
        id,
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
        await setDoc(doc(firebase.db, colExpenses, String(id)), {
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
      return { expense: created } as T;
    }

    return { ok: true } as T;
  };
}
