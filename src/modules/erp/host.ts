import { checkPaymentReceipt } from "./paymentReview";
import type { PaymentsPort } from "../contracts/v1/ports";
import type { Operation } from "./eapproval/api";
let cachedCsrfToken = "";

function getCookie(name: string): string {
  const match = document.cookie.match(new RegExp(`(^| )${name}=([^;]+)`));
  return match ? decodeURIComponent(match[2]) : "";
}

export async function apiRequest<T>(
  path: string,
  init: RequestInit = {},
): Promise<T> {
  const method = (init.method || "GET").toUpperCase();
  const headers: Record<string, string> = {
    ...(init.headers as Record<string, string> | undefined),
  };

  if (method !== "GET" && method !== "HEAD") {
    if (!(init.body instanceof FormData))
      headers["Content-Type"] = headers["Content-Type"] || "application/json";
    headers["X-CSRFToken"] = getCookie("csrftoken") || cachedCsrfToken;
  }

  const res = await fetch(path, {
    signal: AbortSignal.timeout(90000),
    credentials: "include",
    ...init,
    headers,
  }).catch(() => {
    throw new Error("서버 연결에 실패했습니다. 다시 시도해 주세요.");
  });

  const contentType = res.headers.get("content-type") || "";
  if (!contentType.includes("application/json")) {
    throw new Error("서버 응답을 확인할 수 없습니다. 다시 시도해 주세요.");
  }

  if (res.status >= 500)
    throw new Error(
      "서버가 요청을 처리할 수 없습니다. 잠시 후 다시 시도해 주세요.",
    );
  if (!res.ok) {
    let message = `요청 실패 (${res.status})`;
    try {
      const err = await res.json();
      if (err.detail || err.error) message = err.detail || err.error;
    } catch {
      // ignore
    }
    throw new Error(message);
  }
  return res.json() as Promise<T>;
}

export async function connectHost() {
  const session = await apiRequest<{
    csrf_token: string;
    authenticated: boolean;
  }>("/api/v1/me/");
  cachedCsrfToken = session.csrf_token;
  return session;
}
export const hostPayments: PaymentsPort = {
  queue: (page) => apiRequest("/api/v1/erp/payment-queue/?page=" + page),
  async confirm(id, amount, reference_no) {
    const result = await apiRequest("/api/v1/erp/expenses/" + id + "/payments/", {
      method: "POST",
      body: JSON.stringify({ amount, reference_no }),
    });
    checkPaymentReceipt(result, id, amount, reference_no);
  },
};
export const gateway: Operation = (op, data = {}) =>
  apiRequest("/api/eapproval/" + op, {
    method: "POST",
    body: JSON.stringify(data),
  });

export const hostReportUrl = (year: number) =>
  "/api/v1/erp/reports/budget-execution/?format=csv&year=" + year;
