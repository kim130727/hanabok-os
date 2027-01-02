import catalog from "../docs/agent/examples/catalog.json" with { type: "json" };
import { ExpenseSession, expenseTool } from "../src/agent/expenseSession.ts";
import {
  createTenantErpApiRequest,
  createTenantPaymentsPort,
} from "../src/adapters/erpAdapter.ts";
import {
  resetLocalWorkspace,
  subscribeLocalWorkspace,
} from "../src/local/localWorkspaceStore.ts";

export function fixture(count = 2, off = false) {
  const principal = {
    user: "demo",
    session: "synthetic",
    church: "A",
    epoch: "1",
    runtime: "web",
    expires: 5000,
    canQuery: false,
    permissions: ["erp.draft"],
  };
  const scope = { church: "A", year: 2027, versionId: 7, departmentId: 3 };
  const budget = {
    ...scope,
    yearStatus: "ACTIVE",
    versionStatus: "APPROVED",
    selectedVersionId: 7,
    budgetRevision: "b1",
    organizationRevision: "org1",
    canCreate: true,
    departments: [
      { id: 3, name: "교육부", active: true, allowed: true },
      { id: 4, name: "예배부", active: true, allowed: true },
    ],
    lines: Array.from({ length: count }, (_, i) => ({
      ...scope,
      id: 101 + i,
      name: ["교육부 교재비", "교육활동비"][i] ?? "가상 과목 " + i,
      direction: "EXPENSE",
      active: true,
    })),
  };
  const input = {
    budgetVersionId: 7,
    departmentId: 3,
    title: "  합성 교재 신청  ",
    lines: budget.lines.map((l, i) => ({
      budgetLineId: l.id,
      amountKrw: i === 0 ? 200000 : 150000,
    })),
  };
  const events = [];
  const state = { enabled: true, reads: 0, now: 0 };
  const host = {
    resolve: () => principal,
    now: () => state.now,
    enabled: (church, t) =>
      state.enabled && church === principal.church && t.name === expenseTool,
    audit: (e) => {
      events.push(e);
      return true;
    },
    budget: () => {
      state.reads++;
      return budget;
    },
  };
  const session = new ExpenseSession(
    host,
    off
      ? undefined
      : catalog.map((t) => ({ ...t, enabled: t.name === expenseTool })),
  );
  const run = (data = input) => session.submit(data);
  return { session, principal, host, state, budget, input, events, run };
}
export function manual() {
  const ws = resetLocalWorkspace(),
    tenant = { id: "local", name: "합성교회", isDemo: true };
  const api = createTenantErpApiRequest(tenant, null, null),
    payments = createTenantPaymentsPort(tenant, null, async () => null);
  const counts = {
    writes: 0,
    post: 0,
    payment: 0,
    draft: 0,
    submit: 0,
    decision: 0,
  };
  const stop = subscribeLocalWorkspace(() => counts.writes++);
  const request = (path, init) => {
    const route = path.split("?")[0].replace(/\/$/, "");
    if (init?.method === "POST") {
      counts.post++;
      if (route.endsWith("/payments")) counts.payment++;
      if (route.endsWith("/draft")) counts.draft++;
      if (route.endsWith("/submit")) counts.submit++;
      if (/\/(approve|reject|withdraw)$/.test(route)) counts.decision++;
    }
    return api(path, init);
  };
  const before = structuredClone(ws);
  return { ws, request, before, counts, payments, stop };
}
export function approved() {
  const f = manual(),
    { expenses, budgetLines, payables } = f.ws.erp;
  Object.assign(budgetLines[0], {
    reserved_amount: 300000,
    executed_amount: 0,
    available_amount: 700000,
  });
  Object.assign(expenses[0], {
    department_id: 1,
    budget_version_id: 1,
    lines: [{ budget_line_id: 1, amount: 300000 }],
  });
  for (const a of [expenses[0], payables[0]])
    Object.assign(a, {
      paid_amount: 0,
      remaining_amount: 300000,
      status: "APPROVED",
    });
  return f;
}
