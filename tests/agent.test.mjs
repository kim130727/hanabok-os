import assert from "node:assert/strict";
import test from "node:test";
import {
  fixture,
  fields,
  copy,
  expense,
  inspect,
  apply,
  deployment,
} from "./agent-fixture.mjs";
import { BoundaryError, registry, header } from "../src/agent/contract.ts";
import { BusinessExecutor } from "../src/agent/executor.ts";
import { resetLocalWorkspace } from "../src/local/localWorkspaceStore.ts";
import { createTenantErpApiRequest } from "../src/adapters/erpAdapter.ts";
const failed = (r, code) =>
  assert.deepEqual(r, { ...header(r), status: "failed", error: code });
const ok = (r) => assert.equal(r.status, "succeeded");
const info = (c, patch) => ({ ...c, input: { ...c.input, ...patch } });
test("01 trusted catalog filtered by runtime", () => {
  assert.equal(registry().size, 5);
  for (const [runtime, n] of [
    ["server", 2],
    ["web", 3],
  ]) {
    const f = fixture(runtime);
    assert.equal(f.ex.list(f.ctx).length, n);
  }
});
test("02 duplicate registration", () =>
  assert.throws(() => registry([...deployment, ...deployment]), BoundaryError));
test("03 invalid permission, runtime and additional properties", () => {
  for (const change of [
    { permission: "*" },
    { runtime: "server" },
    { url: "x" },
    { requiresConfirmation: true },
  ])
    assert.throws(
      () => registry([{ ...deployment[0], ...change }]),
      BoundaryError,
    );
});
test("04 boundary rejects forged and malformed commands", async () => {
  const f = fixture();
  for (const c of [
    null,
    { ...inspect, tool: "exec" },
    { ...inspect, church: "A" },
    { ...inspect, user: "U", permissions: ["members.import"] },
    info(apply, { rowIds: ["r1", "r1"] }),
    { ...apply, approvalRef: undefined },
    info(inspect, { fileRef: "../a" }),
  ])
    await assert.rejects(f.run(c), BoundaryError);
  const unregistered = fixture("server", deployment.slice(0, 2));
  await assert.rejects(unregistered.run(inspect), BoundaryError);
  assert.equal(f.calls.length, 0);
});
test("05 deployment and church fail closed by default", () => {
  const f = fixture("server", undefined);
  const ex = new BusinessExecutor(f.host, f.products);
  assert.deepEqual(ex.list(ex.context()), []);
  f.enabled.clear();
  assert.deepEqual(f.ex.list(f.ctx), []);
});
test("06 disabled tools never reach product checks or functions", async () => {
  for (const runtime of ["web", "server"]) {
    const f = fixture(runtime);
    f.enabled.clear();
    for (const c of [fields, copy, expense, inspect, apply])
      failed(await f.run(c), "UNSUPPORTED");
    assert.throws(() => f.review(), /UNSUPPORTED/);
    assert.deepEqual(
      [f.checks.length, f.calls.length, f.storage.size],
      [0, 0, 0],
    );
  }
});
test("07 M1 inspect enabled alone, real CSV 4=2+1+1", async () => {
  const f = fixture();
  f.enabled.delete(apply.tool);
  assert.deepEqual((await f.run(inspect)).output, {
    batchId: "b1",
    batchVersion: "v1",
    total: 4,
    valid: 2,
    duplicate: 1,
    invalid: 1,
  });
  failed(await f.run(apply), "UNSUPPORTED");
  assert.deepEqual(f.calls, [inspect.tool]);
});
test("08 disabled after approval, workflow and result-only recovery", async () => {
  const f = fixture(),
    c = f.approve();
  f.enabled.delete(apply.tool);
  failed(await f.run(c), "UNSUPPORTED");
  assert.equal(f.calls.length, 0);
  const w = fixture("web");
  ok(await w.run(fields));
  w.enabled.delete(copy.tool);
  failed(await w.run(copy), "UNSUPPORTED");
  assert.deepEqual(w.calls, [fields.tool]);
  const g = fixture();
  ok(await g.run(g.approve()));
  g.enabled.clear();
  failed(await g.run(apply), "UNSUPPORTED");
  ok(await g.ex.getOperation(g.ctx, g.events.at(-2).operationId));
  assert.equal(g.calls.length, 1);
});
test("09 missing port and incompatible protocol", async () => {
  const f = fixture();
  failed(await f.run({ ...inspect, version: "1.0.0" }), "UNSUPPORTED");
  const ex = new BusinessExecutor(f.host, {}, deployment);
  failed(await ex.execute(ex.context(), inspect), "UNSUPPORTED");
  assert.equal(f.calls.length, 0);
});
test("10 web and server separation", async () => {
  failed(await fixture().run(expense), "UNSUPPORTED");
  failed(await fixture("web").run(inspect), "UNSUPPORTED");
});
test("11 expired, logged out or forged context", async () => {
  const f = fixture();
  failed(await f.run(inspect, f.principal), "FORBIDDEN");
  f.state.auth = false;
  failed(await f.run(inspect), "FORBIDDEN");
  f.state.auth = true;
  f.state.time = 9000;
  failed(await f.run(inspect), "FORBIDDEN");
  assert.equal(f.calls.length, 0);
});
test("12 missing permission hides, rejects execution and approval", async () => {
  const f = fixture();
  f.principal.permissions = [];
  const ctx = f.ex.context();
  assert.deepEqual(f.ex.list(ctx), []);
  failed(await f.run(inspect, ctx), "FORBIDDEN");
  assert.throws(() => f.ex.review(ctx, apply), /FORBIDDEN/);
});
test("13 S1 foreign file and batch return no detail", async () => {
  const f = fixture();
  f.principal.church = "B";
  for (const c of [inspect, apply])
    failed(await f.run(c, f.ex.context()), "FORBIDDEN");
  assert.equal(f.calls.length, 0);
});
test("14 operation requires owner, church, execution and query permissions", async () => {
  const f = fixture();
  ok(await f.run(f.approve()));
  const id = f.events.at(-1).operationId,
    initial = structuredClone(f.principal);
  for (const patch of [
    { user: "other" },
    { church: "B" },
    { permissions: [] },
    { canQuery: false },
  ]) {
    Object.assign(f.principal, initial, patch);
    await assert.rejects(f.ex.getOperation(f.ex.context(), id), /FORBIDDEN/);
  }
});
test("15 S2 revoke after confirmation or inside audit", async () => {
  for (const late of [false, true]) {
    const f = fixture(),
      c = f.approve(),
      revoke = () => {
        f.principal.permissions = [];
      };
    if (late) f.state.hook = revoke;
    else revoke();
    failed(await f.run(c), "FORBIDDEN");
    assert.deepEqual([f.calls.length, f.storage.size], [0, 0]);
  }
});
test("16 tenant switch invalidates captured context and approval", async () => {
  const f = fixture(),
    c = f.approve();
  f.principal.church = "B";
  f.principal.epoch = "2";
  failed(await f.run(c), "FORBIDDEN");
  failed(await f.run(c, f.ex.context()), "FORBIDDEN");
  assert.equal(f.storage.size, 0);
});
test("17 missing approval, no expiry policy", async () => {
  const f = fixture();
  failed(await f.run(apply), "FORBIDDEN");
  f.host.ttlMs = undefined;
  failed(await f.run(apply), "UNSUPPORTED");
  assert.equal(f.calls.length, 0);
});
test("18 M2 selection substitution", async () => {
  const f = fixture(),
    c = f.approve();
  failed(await f.run(info(c, { rowIds: ["r2"] })), "FORBIDDEN");
  failed(await f.run(c), "FORBIDDEN");
  assert.equal(f.storage.size, 0);
});
test("19 expired and consumed approval", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.time += 100;
  failed(await f.run(c), "STALE");
  const d = f.approve();
  ok(await f.run(d));
  failed(await f.run({ ...d, idempotencyKey: "different" }), "CONFLICT");
  assert.equal(f.calls.length, 1);
});
test("20 same key, normalized selection, new request ID", async () => {
  const f = fixture(),
    c = f.approve();
  const r = await f.run(c);
  ok(r);
  assert.deepEqual(
    await f.run({ ...info(c, { rowIds: ["r2", "r1"] }), requestId: "retry" }),
    { ...r, requestId: "retry" },
  );
  assert.deepEqual([f.calls.length, f.storage.size], [1, 2]);
});
test("21 key reuse with changed input", async () => {
  const f = fixture(),
    c = f.approve();
  ok(await f.run(c));
  failed(await f.run(info(c, { rowIds: ["r1"] })), "CONFLICT");
});
test("22 simultaneous registration held before adapter returns", async () => {
  const f = fixture(),
    c = f.approve();
  const [a, b] = await Promise.all([f.run(c), f.run(c)]);
  ok(a);
  assert.equal(b.status, "unknown");
  assert.deepEqual(await f.ex.getOperation(f.ctx, b.operationId), a);
  assert.deepEqual([f.calls.length, f.storage.size], [1, 2]);
});
test("23 M3 response loss, lookup only, no re-registration", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.lost = true;
  const r = await f.run(c);
  assert.equal(r.status, "unknown");
  const id = r.operationId,
    receipt = f.receipts.get(id);
  f.receipts.clear();
  assert.deepEqual(await f.run(c), r);
  f.receipts.set(id, receipt);
  assert.deepEqual(await f.ex.getOperation(f.ctx, id), receipt);
  assert.deepEqual(await f.run({ ...c, requestId: "retry" }), {
    ...receipt,
    requestId: "retry",
  });
  assert.deepEqual([f.calls.length, f.storage.size], [1, 2]);
});
test("24 A1 audit fails before first write", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.audit = false;
  failed(await f.run(c), "DEPENDENCY_FAILED");
  assert.deepEqual([f.calls.length, f.storage.size], [0, 0]);
});
test("25 empty, uncorrelated and unsupported completion evidence", async () => {
  for (const result of [
    undefined,
    { ok: true },
    {
      ...header(expense),
      status: "succeeded",
      output: { totalKrw: 1, lineCount: 2 },
    },
    ...[
      { version: "2.0.0" },
      { tool: "office.build_copy" },
      { requestId: "another" },
    ].map((change) => ({
      ...header(expense),
      ...change,
      status: "succeeded",
      output: { totalKrw: 350000, lineCount: 2 },
    })),
  ]) {
    const f = fixture("web");
    f.state.override = () => result;
    failed(await f.run(expense), "DEPENDENCY_FAILED");
  }
  const g = fixture();
  g.state.override = (c) => ({
    ...header(c),
    status: "succeeded",
    output: { receiptId: "fake", created: 2 },
  });
  assert.equal((await g.run(g.approve())).status, "unknown");
  assert.equal(g.storage.size, 0);
});
test("26 preview E1, temporary copy only", async () => {
  const f = fixture("web");
  assert.deepEqual((await f.run(expense)).output, {
    totalKrw: 350000,
    lineCount: 2,
  });
  ok(await f.run(fields));
  ok(await f.run(copy));
  assert.notEqual(f.artifacts.get("doc1"), f.original);
  assert.deepEqual(f.original, new Uint8Array([1, 2, 3]));
  assert.equal(f.storage.size, 0);
});
test("27 one dependency fails independently", async () => {
  const f = fixture("web");
  f.state.fail = fields.tool;
  failed(await f.run(fields), "DEPENDENCY_FAILED");
  ok(await f.run(expense));
});
test("28 all disabled, manual OS draft still works", async () => {
  const f = fixture();
  f.enabled.clear();
  const ws = resetLocalWorkspace();
  const api = createTenantErpApiRequest(
    { id: "local", isDemo: true },
    null,
    null,
  );
  const n = ws.erp.expenses.length;
  const r = await api("/api/v1/erp/expenses/", {
    method: "POST",
    body: JSON.stringify({
      lines: [{ amount: "20만원" }, { amount: "15만원" }],
    }),
  });
  assert.equal(r.expense.total_amount, 350000);
  assert.equal(ws.erp.expenses.length, n + 1);
  assert.deepEqual(f.ex.list(f.ctx), []);
});
test("29 no sensitive body, token or key in audit and errors", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.fail = c.tool;
  const r = await f.run(c);
  const text = JSON.stringify([r, f.events]);
  for (const value of [
    c.approvalRef,
    c.idempotencyKey,
    "SECRET",
    "rowIds",
    "batchId",
    "input",
    "SESSION_SECRET",
  ])
    assert.ok(!text.includes(value));
  assert.equal(r.status, "unknown");
});
test("document read, stale tab and missing fields", async () => {
  const f = fixture("web");
  failed(
    await f.run(
      info(fields, {
        fields: [...fields.input.fields, ...fields.input.fields],
      }),
    ),
    "INVALID_INPUT",
  );
  ok(await f.run(fields));
  f.principal.document.tab = "next";
  failed(await f.run(copy, f.ex.context()), "STALE");
  f.state.read = false;
  failed(await f.run(fields, f.ex.context()), "FORBIDDEN");
  assert.equal(f.artifacts.size, 0);
});
test("M4 newly duplicated row blocks entire operation", async () => {
  const f = fixture(),
    c = f.approve();
  f.storage.add("r1");
  failed(await f.run(c), "CONFLICT");
  assert.equal(f.calls.length, 0);
  assert.equal(f.storage.size, 1);
});
test("post-dispatch audit loss does not permit another write", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.hook = (e) => {
    if (e.status === "succeeded") f.state.audit = false;
  };
  assert.equal((await f.run(c)).status, "unknown");
  assert.equal((await f.run(c)).status, "unknown");
  assert.equal(f.calls.length, 1);
});
test("review is single use, stale revision and excluded rows cannot be applied", async () => {
  const f = fixture(),
    rev = f.review();
  assert.deepEqual(rev.summary.excluded, ["r3", "r4"]);
  assert.throws(() => f.review(info(apply, { rowIds: ["r3"] })), /CONFLICT/);
  const c = rev.confirm();
  assert.throws(() => rev.confirm(), /FORBIDDEN/);
  f.state.revision = "changed";
  failed(await f.run(c), "STALE");
  assert.equal(f.calls.length, 0);
});

test("unknown operation holds selected rows even with a fresh key", async () => {
  const f = fixture(),
    c = f.approve();
  const next = f.approve({
    ...info(apply, { rowIds: ["r1"] }),
    idempotencyKey: "different",
  });
  f.state.override = () => ({ ok: true });
  assert.equal((await f.run(c)).status, "unknown");
  failed(await f.run(next), "CONFLICT");
  assert.equal(f.calls.length, 1);
});
test("consumed reference cannot authorize new work even without changed data", async () => {
  const f = fixture(),
    c = f.approve();
  f.state.override = (c) => ({
    ...header(c),
    status: "failed",
    error: "CANCELLED",
  });
  failed(await f.run(c), "CANCELLED");
  failed(await f.run({ ...c, idempotencyKey: "another" }), "FORBIDDEN");
  assert.equal(f.calls.length, 1);
});
test("expiry, approval identity, batch version, review failure and disabled policy at dispatch", async () => {
  const f = fixture(),
    c = f.approve();
  f.principal.session = "another";
  failed(await f.run(c, f.ex.context()), "FORBIDDEN");
  const g = fixture(),
    d = g.approve();
  g.state.version = "v2";
  failed(await g.run(d), "STALE");
  const h = fixture(),
    e = h.approve();
  h.state.hook = () => h.enabled.clear();
  failed(await h.run(e), "UNSUPPORTED");
  const j = fixture();
  j.products[apply.tool].check = () => {
    throw new Error("SECRET");
  };
  assert.throws(() => j.review(), /^Error: DEPENDENCY_FAILED$/);
  assert.equal(
    f.calls.length + g.calls.length + h.calls.length + j.calls.length,
    0,
  );
});
test("invalid expense aggregate, blank title, wrong owner, stale preview", async () => {
  const f = fixture("web");
  failed(await f.run(info(expense, { title: "  " })), "INVALID_INPUT");
  failed(
    await f.run(
      info(expense, {
        lines: [
          { amountKrw: Number.MAX_SAFE_INTEGER, budgetLineId: 1 },
          { amountKrw: 1, budgetLineId: 2 },
        ],
      }),
    ),
    "INVALID_INPUT",
  );
  failed(await f.run(info(expense, { departmentId: 4 })), "FORBIDDEN");
  failed(await f.run(info(fields, { templateVersion: "v0" })), "STALE");
  assert.equal(f.calls.length, 0);
});

test("review is bound to its original context, malformed product errors never reach audit", async () => {
  const f = fixture(),
    review = f.review();
  assert.equal(review.belongsTo(f.ctx), true);
  f.principal.church = "B";
  assert.equal(review.belongsTo(f.ctx), false);
  assert.equal(review.belongsTo(f.ex.context()), false);
  const g = fixture();
  g.products[apply.tool].check = () => "SECRET_TEXT";
  assert.throws(() => g.review(), /^Error: DEPENDENCY_FAILED$/);
  failed(await g.run(apply), "DEPENDENCY_FAILED");
  assert.ok(!JSON.stringify(g.events).includes("SECRET_TEXT"));
});
