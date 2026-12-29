import {
  collection,
  doc,
  getDocs,
  serverTimestamp,
  setDoc,
} from "firebase/firestore";
import type { User } from "firebase/auth";
import { tenantCollectionPath, type TenantFirebaseBundle } from "../tenant/firebasePool";
import type { ChurchTenantConfig } from "../tenant/types";

export type ErpApiRequest = <T>(path: string, init?: RequestInit) => Promise<T>;

export function createTenantErpApiRequest(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
  user: User | null,
): ErpApiRequest {
  const year = new Date().getFullYear();
  let localLines = [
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
  ];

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
  }> = [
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
  ];

  let nextExpenseId = 600;
  const colExpenses = tenantCollectionPath(tenant, "expenses");

  return async function apiRequest<T>(path: string, init?: RequestInit): Promise<T> {
    const method = (init?.method ?? "GET").toUpperCase();

    if (path.includes("/budgets")) {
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
      if (firebase && !tenant.isDemo) {
        try {
          const snap = await getDocs(collection(firebase.db, colExpenses));
          if (!snap.empty) {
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
                approval_document_id: null,
                approval_status: null,
                can_view_document: true,
              });
            });
            localExpenses = loaded;
          }
        } catch {
          // 권한 또는 초기 빈 컬렉션 시 로컬 목록 유지
        }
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
      localExpenses = [created, ...localExpenses];

      if (firebase && user && !tenant.isDemo) {
        await setDoc(doc(firebase.db, colExpenses, String(id)), {
          numericId: id,
          fiscalYear: year,
          title: created.title,
          amount: total,
          paidAmount: 0,
          status: "DRAFT",
          requesterUid: user.uid,
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }

      return { expense: created } as T;
    }

    return { ok: true } as T;
  };
}
