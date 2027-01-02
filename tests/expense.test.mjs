import { adminApi } from "../src/admin/api.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { BoundaryError } from "../src/agent/contract.ts";
import {
  approvalId,
  checkExpenseAction,
  checkDraft,
} from "../src/modules/erp/erpReceipt.ts";
import {
  approvalNumber,
  verifySettlement,
} from "../src/adapters/erpSettlement.ts";
import { fixture, manual, approved } from "./expense-fixture.mjs";
const ok = (r) => assert.equal(r.status, "succeeded");
const fail = (r, code) => {
  assert.equal(r.status, "failed");
  assert.equal(r.error, code);
  assert.ok(!r.output);
};
const path = "/api/v1/erp/expenses/";
const post = (body) => ({ method: "POST", body: JSON.stringify(body) });
const money = (f, n) => ({
  ...f.input,
  lines: [{ budgetLineId: 101, amountKrw: n }],
});
function local(t, seed = manual) {
  const f = seed();
  t.after(f.stop);
  return f;
}

test("01–03 E1 real ERP mapped form, order, trimmed title and output", async () => {
  const f = fixture();
  const r = await f.run();
  ok(r);
  assert.deepEqual(r.output, { totalKrw: 350000, lineCount: 2 });
  assert.deepEqual(f.session.reviewed(), {
    ...r.output,
    form: {
      title: "합성 교재 신청",
      department_id: 3,
      budget_version_id: 7,
      lines: [
        { budget_line_id: 101, amount: 200000 },
        { budget_line_id: 102, amount: 150000 },
      ],
    },
  });
  f.input.lines.reverse();
  ok(await f.run());
  assert.deepEqual(
    f.session.reviewed().form.lines.map((l) => l.amount),
    [150000, 200000],
  );
  await assert.rejects(f.run({ ...f.input, amount: 999 }), BoundaryError);
  await assert.rejects(f.run({ ...f.input, church: "B" }), BoundaryError);
});
test("04 blank titles", async () => {
  const f = fixture();
  await assert.rejects(f.run({ ...f.input, title: "" }), BoundaryError);
  fail(await f.run({ ...f.input, title: "  " }), "INVALID_INPUT");
});
test("05 strict command amounts differ from manual inputs", async () => {
  const f = fixture();
  for (const v of [0, -1, 1.2, undefined, null, "20만원", NaN, Infinity, true])
    await assert.rejects(f.run(money(f, v)), BoundaryError);
});
test("06 positive safe integer and aggregate bounds", async () => {
  const f = fixture(),
    n = Number.MAX_SAFE_INTEGER;
  ok(await f.run(money(f, n)));
  await assert.rejects(f.run(money(f, n + 1)), BoundaryError);
  f.input.lines[0].amountKrw = n;
  fail(await f.run(), "INVALID_INPUT");
});
test("07 only 1 through 100 rows", async () => {
  for (const n of [1, 100]) ok(await fixture(n).run());
  for (const n of [0, 101])
    await assert.rejects(fixture(n).run(), BoundaryError);
});
test("08 repeat requires correction, no partial result", async () => {
  const f = fixture();
  ok(await f.run());
  f.input.lines[1].budgetLineId = 101;
  fail(await f.run(), "INVALID_INPUT");
  assert.equal(f.session.reviewed(), undefined);
});
test("09 missing, inactive and unknown versions fail closed", async () => {
  for (const patch of [
    { selectedVersionId: 8 },
    { versionId: 0 },
    { yearStatus: "CLOSED" },
    { versionStatus: "DRAFT" },
    { organizationRevision: "" },
    { budgetRevision: "" },
  ]) {
    const f = fixture();
    Object.assign(f.budget, patch);
    fail(await f.run(), "STALE");
  }
  const f = fixture();
  fail(await f.run({ ...f.input, budgetVersionId: 99 }), "STALE");
  f.host.budget = () => undefined;
  fail(await f.run(), "FORBIDDEN");
});
test("10–11 other department, fiscal year, income, inactive and foreign lines", async () => {
  for (const [patch, code] of [
    [{ departmentId: 4 }, "FORBIDDEN"],
    [{ year: 2026 }, "STALE"],
    [{ versionId: 8 }, "STALE"],
    [{ active: false }, "STALE"],
    [{ direction: "INCOME" }, "INVALID_INPUT"],
    [{ church: "B" }, "FORBIDDEN"],
    [{ id: 300 }, "STALE"],
  ]) {
    const f = fixture();
    Object.assign(f.budget.lines[0], patch);
    fail(await f.run(), code);
  }
  const f = fixture();
  fail(await f.run({ ...f.input, departmentId: 4 }), "FORBIDDEN");
  f.budget.church = "B";
  fail(await f.run(), "FORBIDDEN");
});
test("12–13 missing, expired and withdrawn permissions", async () => {
  for (const revoke of [
    (f) => (f.budget.canCreate = false),
    (f) => (f.principal.permissions = []),
    (f) => (f.state.now = 5000),
    (f) => (f.budget.departments[0].allowed = false),
  ]) {
    const f = fixture();
    ok(await f.run());
    revoke(f);
    assert.equal(f.session.reviewed(), undefined);
    fail(await f.run(), "FORBIDDEN");
  }
});
test("14 expiry on change, stale during refresh, late church response", async () => {
  for (const change of [
    (f) => (f.budget.budgetRevision = "b2"),
    (f) => (f.budget.organizationRevision = "org2"),
    (f) => (f.budget.departmentId = 4),
    (f) => (f.budget.lines[0].active = false),
    (f) => (f.principal.church = "B"),
    (f) => f.session.clear(),
  ]) {
    const f = fixture();
    ok(await f.run());
    change(f);
    assert.equal(f.session.reviewed(), undefined);
  }
  for (const change of [
    (f) => (f.budget.budgetRevision = "b3"),
    (f) => (f.principal.church = "B"),
    (f) => (f.principal.permissions = []),
    (f) => f.session.clear(),
  ]) {
    const f = fixture();
    let resume;
    f.host.refresh = () => new Promise((r) => (resume = r));
    const pending = f.run();
    change(f);
    resume();
    fail(
      await pending,
      f.principal.church === "B" || !f.principal.permissions.length
        ? "FORBIDDEN"
        : "STALE",
    );
    assert.equal(f.session.reviewed(), undefined);
  }
});
test("15 default catalog and immediate disable stop before product access", async () => {
  for (const off of [true, false]) {
    const f = fixture(2, off);
    if (!off) f.state.enabled = false;
    fail(await f.run(), "UNSUPPORTED");
    assert.equal(f.state.reads, 0);
    assert.equal(f.session.selection(), undefined);
  }
});
test("16–17 E1 existing OS ledger and budget unchanged, only audit written", async (t) => {
  const m = local(t),
    f = fixture();
  const fetch = t.mock.method(globalThis, "fetch", () =>
    assert.fail("unexpected network"),
  );
  const payment = t.mock.method(m.payments, "confirm");
  const before = structuredClone(await m.request("/api/v1/erp/budgets/"));
  for (const [i, line] of f.budget.lines.entries()) {
    const { approved_amount, reserved_amount, executed_amount, available_amount } = before.lines[i];
    Object.assign(line, { approved_amount, reserved_amount, executed_amount, available_amount });
  }
  const projection = structuredClone(f.budget);
  ok(await f.run());
  assert.deepEqual(f.budget, projection);
  f.session.clear();
  assert.deepEqual(m.ws, m.before);
  assert.deepEqual(
    (await m.request("/api/v1/erp/budgets/")).lines,
    before.lines,
  );
  assert.ok(Object.values(m.counts).every((v) => v === 0));
  assert.equal(payment.mock.callCount() + fetch.mock.callCount(), 0);
  assert.equal(f.events.length, 1);
});
test("18–19 E2 exact paths and methods, unsupported writes never mutate", async (t) => {
  const m = local(t);
  for (const route of [
    "501/payments/",
    "501/submit/",
    "501/payments/trailing",
    "501/",
    "/",
    "../expenses/",
  ]
    .map((x) => path + x)
    .concat([
      "/other" + path,
      ...["draft", "submit", "approve", "reject", "withdraw"].map(
        (x) => "/api/eapproval/" + x,
      ),
    ])) {
    await assert.rejects(m.request(route, post({ amount: 1000 })), {
      code: "UNSUPPORTED",
    });
  }
  for (const method of ["PATCH", "DELETE", "PUT"])
    await assert.rejects(m.request(path, { method }), { code: "UNSUPPORTED" });
  await assert.rejects(m.request(path + "501/payments/", { method: "GET" }), {
    code: "UNSUPPORTED",
  });
  assert.deepEqual(m.ws, m.before);
});
test("20 wrong target and approval identifiers", async (t) => {
  const m = local(t);
  await assert.rejects(
    m.request(path + "9001/payments/", post({ amount: 100 })),
  );
  await assert.rejects(m.payments.confirm(9001, 100, "wrong"));
  assert.throws(() => approvalId({ expense: { id: 501 } }));
  assert.throws(() => approvalNumber({ numericId: 501 }));
  assert.equal(
    approvalNumber({ numericId: 501, approvalNumericId: 9001 }),
    9001,
  );
  await assert.rejects(
    checkExpenseAction(m.request, { expense: { id: 9001 } }, 501),
  );
  assert.deepEqual(m.ws, m.before);
});
test("21 no false success on missing, mismatched or refused results", async () => {
  const paid = {
    status: "PAID",
    id: "expense",
    churchId: "A",
    amount: 1000,
    paidAmount: 1000,
    approvalStatus: "APPROVED",
  };
  for (const value of [
    {},
    { ok: true },
    { error: "failed", expense: paid },
    { success: false, expense: paid },
    { expense: { ...paid, id: "wrong" } },
    { expense: { ...paid, id: undefined } },
    { expense: { ...paid, churchId: "B" } },
  ]) {
    await assert.rejects(
      verifySettlement(Response.json(value), "expense", "A"),
    );
  }
  await assert.rejects(
    verifySettlement(
      Response.json({ expense: paid }, { status: 403 }),
      "expense",
      "A",
    ),
  );
  await assert.rejects(verifySettlement(new Response(""), "expense", "A"));
  await verifySettlement(Response.json({ expense: paid }), "expense", "A");
  for (const raw of [
    {},
    { ok: false },
    { status: "UNSUPPORTED" },
    { error: "denied" },
  ]) {
    assert.throws(() => approvalId(raw));
    assert.throws(() => checkDraft(raw, 1, []));
  }
});
test("22 partial and final payment convert reservation once", async (t) => {
  const { ws, payments } = local(t, approved);
  const b = ws.erp.budgetLines[0];
  const balances = () => [
    b.approved_amount,
    b.reserved_amount,
    b.executed_amount,
    b.available_amount,
  ];
  assert.deepEqual(balances(), [1000000, 300000, 0, 700000]);
  await payments.confirm(501, 100000, "p1");
  assert.deepEqual(balances(), [1000000, 200000, 100000, 700000]);
  await payments.confirm(501, 200000, "p2");
  assert.deepEqual(balances(), [1000000, 0, 300000, 700000]);
  assert.equal(ws.erp.expenses[0].status, "PAID");
  assert.equal((await payments.queue(1)).count, 0);
  await assert.rejects(payments.confirm(501, 1, "p3"));
});
test("23 cancelled, rejected, mismatched and unapproved block payment", async (t) => {
  for (const change of [
    { status: "CANCELLED" },
    { status: "REJECTED" },
    { approval_status: "REJECTED" },
    { approval_status: null },
    { approval_document_id: 444 },
    { status: "PAID" },
  ]) {
    const { ws, payments } = local(t, approved);
    Object.assign(ws.erp.expenses[0], change);
    const before = structuredClone(ws);
    await assert.rejects(payments.confirm(501, 10, "bad"));
    assert.deepEqual(ws, before);
  }
});
test("24 duplicate clicks, simultaneous payment retries", async (t) => {
  const f = fixture();
  const [a, b] = await Promise.all([f.run(), f.run()]);
  ok(a);
  fail(b, "CONFLICT");
  const { ws, payments } = local(t, approved);
  const results = await Promise.allSettled([
    payments.confirm(501, 100000, "same"),
    payments.confirm(501, 100000, "same"),
  ]);
  assert.equal(results.filter((r) => r.status === "fulfilled").length, 1);
  assert.equal(ws.erp.expenses[0].paid_amount, 100000);
});
test("25 cancellation preserves manual drafts and allocations on reload", async (t) => {
  const m = local(t),
    f = fixture();
  const lines = [
    { budget_line_id: 101, amount: "20만원" },
    { budget_line_id: 102, amount: "150,000원" },
  ];
  await assert.rejects(m.request(path, post({ lines, total_amount: 1 })));
  const { expense } = await m.request(path, post({ lines, title: "수동" }));
  ok(await f.run());
  f.session.clear();
  const read = (await m.request(path)).expenses.find(
    (x) => x.id === expense.id,
  );
  assert.deepEqual(read.lines, [
    { budget_line_id: 101, amount: 200000 },
    { budget_line_id: 102, amount: 150000 },
  ]);
  assert.equal(m.counts.writes, 1);
});
test("28 audit and rejection redact synthetic sensitive inputs", async () => {
  const f = fixture();
  f.input.title = "DO_NOT_LOG";
  ok(await f.run());
  f.principal.permissions = [];
  const r = await f.run();
  fail(r, "FORBIDDEN");
  assert.doesNotMatch(
    JSON.stringify([f.events, r]),
    /DO_NOT_LOG|synthetic|budgetLineId|amountKrw|200000|150000/,
  );
});

test("reservation mismatch in second line leaves both balances and reference intact", async (t) => {
  const { ws, payments } = local(t, approved);
  const [a, b] = ws.erp.budgetLines;
  Object.assign(a, { reserved_amount: 200000, available_amount: 800000 });
  Object.assign(b, {
    department_id: 1,
    reserved_amount: 99999,
    available_amount: 950001,
  });
  ws.erp.expenses[0].lines = [
    { budget_line_id: 1, amount: 200000 },
    { budget_line_id: 2, amount: 100000 },
  ];
  const before = structuredClone(ws);
  await assert.rejects(payments.confirm(501, 300000, "split"));
  assert.deepEqual(ws, before);
  Object.assign(b, { reserved_amount: 100000, available_amount: 950000 });
  await payments.confirm(501, 250000, "split");
  assert.deepEqual(
    [
      a.reserved_amount,
      b.reserved_amount,
      a.executed_amount,
      b.executed_amount,
    ],
    [0, 50000, 200000, 500000],
  );
  await payments.confirm(501, 50000, "last");
  assert.deepEqual(
    [a.available_amount, b.available_amount, b.reserved_amount],
    [800000, 950000, 0],
  );
});
test("read snapshots cannot alter existing payments and expenses", async (t) => {
  const m = local(t);
  const q = await m.payments.queue(1);
  q.items[0].remaining_amount = 9;
  const r = await m.request(path);
  r.expenses[0].approval_status = "REJECTED";
  assert.deepEqual(m.ws, m.before);
});
test("inactive department and disabled during budget refresh fail closed", async () => {
  const a = fixture();
  a.budget.departments[0].active = false;
  fail(await a.run(), "STALE");
  const b = fixture();
  b.host.refresh = async () => {
    b.state.enabled = false;
  };
  fail(await b.run(), "UNSUPPORTED");
  assert.equal(b.session.reviewed(), undefined);
});
test("OS approval POST receipts require the correct ID, church and decision", async (t) => {
  const token = async () => "test-only";
  const body = {
    title: "합성",
    departmentId: "test",
    amount: 300000,
    docType: "EXPENSE",
  };
  const approval = {
    ...body,
    id: "doc-1",
    churchId: "A",
    status: "IN_PROGRESS",
  };
  let response;
  const calls = [];
  t.mock.method(globalThis, "fetch", async (url, init) => {
    calls.push([init.method, url]);
    return response;
  });
  const submit = () => adminApi.submitApproval(token, "A", body);
  const approve = () =>
    adminApi.decideApproval(token, "A", "doc-1", { decision: "APPROVE" });
  for (const r of [
    null,
    {},
    { ok: true },
    { approval: { ...approval, id: "" } },
    { approval: { ...approval, churchId: "B" } },
    { approval: { ...approval, status: "REJECTED" } },
    { approval, success: false },
  ]) {
    response = Response.json(r);
    await assert.rejects(submit());
  }
  response = Response.json({ approval });
  assert.equal((await submit()).approval.id, "doc-1");
  for (const r of [
    {},
    { approval },
    {
      approval: { ...approval, id: "another", status: "APPROVED" },
      erpPaymentQueued: false,
    },
    { approval: { ...approval, status: "REJECTED" }, erpPaymentQueued: false },
  ]) {
    response = Response.json(r);
    await assert.rejects(approve());
  }
  response = Response.json({ error: "SENSITIVE" }, { status: 403 });
  await assert.rejects(approve(), (e) => !e.message.includes("SENSITIVE"));
  response = Response.json({
    approval: { ...approval, status: "APPROVED", erpPaymentExpenseId: "exp-1" },
    erpPaymentQueued: true,
  });
  assert.equal((await approve()).approval.id, "doc-1");
  response = Response.json({
    approval: { ...approval, status: "REJECTED" },
    erpPaymentQueued: false,
  });
  assert.equal(
    (await adminApi.decideApproval(token, "A", "doc-1", { decision: "REJECT" }))
      .approval.status,
    "REJECTED",
  );
  assert.deepEqual(calls[0], ["POST", "/api/churches/A/approvals"]);
  assert.deepEqual(calls.at(-1), [
    "POST",
    "/api/churches/A/approvals/doc-1/decision",
  ]);
});
