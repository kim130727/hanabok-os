import {
  collection,
  doc,
  getDocs,
  serverTimestamp,
  setDoc,
} from "firebase/firestore";
import type { User } from "firebase/auth";
import type { Payable, PaymentsPort } from "../modules/contracts/v1/ports";
import { tenantCollectionPath, type TenantFirebaseBundle } from "../tenant/firebasePool";
import type { ChurchTenantConfig } from "../tenant/types";

export type ErpApiRequest = <T>(path: string, init?: RequestInit) => Promise<T>;

/**
 * 체험 교회(demo)에서 전자결재 최종 승인 -> ERP 지급 대기함 자동 연동을
 * 실시간으로 확인할 수 있도록 하는 인메모리 브리지입니다.
 */
const demoPayablesStore: Payable[] = [
  {
    id: 501,
    title: "교육부 상반기 교재 구입",
    department_name: "교육부",
    approval_document_id: 9001,
    status: "PARTIALLY_PAID",
    total_amount: 300000,
    paid_amount: 100000,
    remaining_amount: 200000,
  },
];

let demoPayableSeq = 510;

export function enqueueDemoPayable(input: {
  title: string;
  departmentName: string;
  amount: number;
  approvalDocumentId?: number;
}): Payable {
  const id = ++demoPayableSeq;
  const item: Payable = {
    id,
    title: input.title,
    department_name: input.departmentName,
    approval_document_id: input.approvalDocumentId ?? 9000 + id,
    status: "APPROVED",
    total_amount: input.amount,
    paid_amount: 0,
    remaining_amount: input.amount,
  };
  demoPayablesStore.unshift(item);
  return item;
}

export function createTenantPaymentsPort(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
  getIdToken: () => Promise<string | null>,
): PaymentsPort {
  const isDemo = Boolean(tenant.isDemo);
  const colExpenses = tenantCollectionPath(tenant, "expenses");
  const expenseDocIdByNumericId = new Map<number, string>();

  return {
    async queue(page = 1) {
      const pageSize = 25;
      if (isDemo) {
        const pending = demoPayablesStore.filter((p) => p.remaining_amount > 0);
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
      if (isDemo) {
        const target = demoPayablesStore.find((p) => p.id === expenseId);
        if (!target) throw new Error("지급대기 건을 찾을 수 없습니다.");
        if (amount > target.remaining_amount) throw new Error("잔액을 초과할 수 없습니다.");
        target.paid_amount += amount;
        target.remaining_amount -= amount;
        if (target.remaining_amount > 0) {
          target.status = "PARTIALLY_PAID";
        }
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
  const isDemo = Boolean(tenant.isDemo);
  let localLines = isDemo
    ? [
        {
          id: 1,
          department_id: 1,
          item_id: 101,
          item_code: "EDU-01",
          item_name: "교육부 교재비",
          direction: "EXPENSE" as const,
          category_name: "교육사역",
          department_name: "교육부",
          amount: 1000000,
          approved_amount: 1000000,
          reserved_amount: 300000,
          executed_amount: 200000,
          available_amount: 500000,
          basis_note: "주일학교 교재 및 활동비",
        },
        {
          id: 2,
          department_id: 2,
          item_id: 201,
          item_code: "WOR-01",
          item_name: "예배부 음향·방송 유지비",
          direction: "EXPENSE" as const,
          category_name: "예배사역",
          department_name: "예배부",
          amount: 1500000,
          approved_amount: 1500000,
          reserved_amount: 0,
          executed_amount: 450000,
          available_amount: 1050000,
          basis_note: "예배 방송 장비 관리",
        },
      ]
    : [];

  let localExpenses: Array<{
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
    can_view_document: boolean;
  }> = isDemo
    ? [
        {
          id: 501,
          fiscal_year: year,
          title: `${tenant.name} 교육부 상반기 교재 구입`,
          total_amount: 300000,
          paid_amount: 100000,
          remaining_amount: 200000,
          status: "PARTIALLY_PAID",
          status_label: "부분 지급",
          approval_document_id: 9001,
          approval_status: "APPROVED",
          can_view_document: true,
        },
      ]
    : [];

  let nextExpenseId = 600;
  const colExpenses = tenantCollectionPath(tenant, "expenses");
  const colBudgets = tenantCollectionPath(tenant, "budgets");

  return async function apiRequest<T>(path: string, init?: RequestInit): Promise<T> {
    const method = (init?.method ?? "GET").toUpperCase();

    if (path.includes("/budgets")) {
      if (!isDemo && firebase) {
        const snap = await getDocs(collection(firebase.db, colBudgets));
        const loadedLines: typeof localLines = [];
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
        localLines = loadedLines;
      }
      return {
        permissions: {
          can_manage_budget: isDemo,
          can_approve_budget: isDemo,
          can_create_expense: true,
          can_confirm_payment: isDemo,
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
        lines: localLines,
      } as T;
    }

    if (path.includes("/expenses") && method === "GET") {
      if (firebase && !isDemo) {
        const snap = await getDocs(collection(firebase.db, colExpenses));
        const loaded: typeof localExpenses = [];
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
        localExpenses = loaded;
      }
      return { expenses: localExpenses } as T;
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
      if (firebase && user && !isDemo) {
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
      localExpenses = [created, ...localExpenses];

      return { expense: created } as T;
    }

    return { ok: true } as T;
  };
}
