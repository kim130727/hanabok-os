import { BusinessExecutor } from "../src/agent/executor.ts";
import { header } from "../src/agent/contract.ts";
import { expenseAmounts } from "../src/modules/erp/expenseAmounts.ts";
import { reviewImport } from "../src/adapters/importReview.ts";
import catalog from "../docs/agent/examples/catalog.json" with { type: "json" };
import pairs from "../docs/agent/examples/cases.json" with { type: "json" };
export const [fields, copy, expense, inspect, apply] = pairs.map(
  (v) => v.command,
);
export const deployment = catalog.map((t) => ({ ...t, enabled: true }));

// References scoped to synthetic church A / user U. Never install in the production shell.
export function fixture(runtime = "server", entries = deployment) {
  const principal = {
    church: "A",
    user: "U",
    session: "SESSION_SECRET",
    epoch: "1",
    runtime,
    expires: 9000,
    canQuery: true,
    permissions: deployment.map((t) => t.permission),
    document: { id: "report", version: "v3", tab: "T" },
  };
  const events = [],
    calls = [],
    checks = [],
    storage = new Set(),
    receipts = new Map(),
    artifacts = new Map();
  const enabled = new Set(deployment.map((t) => t.name));
  const state = {
    time: 1,
    auth: true,
    audit: true,
    version: "v1",
    read: true,
    revision: "initial",
    lost: false,
    fail: "",
    preview: null,
    override: null,
  };
  const host = {
    now: () => state.time,
    resolve: () => (state.auth ? principal : undefined),
    ttlMs: 100,
    enabled: (_, t) => enabled.has(t.name),
    audit: (event) => {
      events.push(event);
      state.hook?.(event);
      return state.audit;
    },
  };
  const success = (c, output) => ({
    ...header(c),
    status: "succeeded",
    output,
  });
  const total = (c) =>
    expenseAmounts({
      lines: c.input.lines.map((l) => ({ amount: l.amountKrw })),
    }).total;
  const scope = (p) =>
    JSON.stringify([p.church, p.user, p.session, p.document]);
  const original = new Uint8Array([1, 2, 3]);
  const adapter = {
    check(p, c) {
      checks.push(c.tool);
      const i = c.input;
      if (p.church !== "A" || p.user !== "U") return "FORBIDDEN";
      switch (c.tool) {
        case fields.tool:
          if (!state.read || i.templateId !== p.document.id) return "FORBIDDEN";
          if (i.templateVersion !== p.document.version) return "STALE";
          if (
            i.fields.length !== 1 ||
            i.fields[0].key !== "subject" ||
            !i.fields[0].value.trim()
          )
            return "INVALID_INPUT";
          break;
        case copy.tool:
          if (!state.read || i.previewId !== "pv1") return "FORBIDDEN";
          if (state.preview !== scope(p)) return "STALE";
          break;
        case expense.tool:
          if (i.departmentId !== 3) return "FORBIDDEN";
          if (i.budgetVersionId !== 7) return "STALE";
          try {
            total(c);
          } catch {
            return "INVALID_INPUT";
          }
          break;
        case inspect.tool:
          if (i.fileRef !== "file1") return "FORBIDDEN";
          break;
        case apply.tool:
          if (i.batchId !== "b1") return "FORBIDDEN";
          if (i.batchVersion !== state.version) return "STALE";
          if (i.rowIds.some((id) => storage.has(id))) return "CONFLICT";
          return {
            revision: state.revision,
            eligible: ["r1", "r2"],
            excluded: ["r3", "r4"],
          };
      }
      return { revision: "checked" };
    },
    async run(p, c, id) {
      calls.push(c.tool);
      if (state.fail === c.tool) throw new Error("SECRET_CONTENT");
      if (state.override) return state.override(c);
      switch (c.tool) {
        case fields.tool:
          state.preview = scope(p);
          return success(c, {
            previewId: "pv1",
            fieldCount: c.input.fields.length,
          });
        case copy.tool:
          artifacts.set("doc1", original.slice());
          return success(c, {
            artifactId: "doc1",
            byteLength: original.length,
          });
        case expense.tool:
          return success(c, {
            totalKrw: total(c),
            lineCount: c.input.lines.length,
          });
        case inspect.tool: {
          const f = new File(
            ["member_no,name\n1,SYNTH_ONE\n2,SYNTH_TWO\n1,SYNTH_ONE\n4,\n"],
            "synthetic.csv",
          );
          const {
            batch: { summary: s },
          } = await reviewImport(f, 1, []);
          state.summary = {
            batchId: "b1",
            batchVersion: state.version,
            total: s.total_rows,
            valid: s.valid_rows,
            duplicate: s.duplicate_rows,
            invalid: s.error_rows,
          };
          return success(c, state.summary);
        }
        case apply.tool: {
          for (const r of c.input.rowIds) storage.add(r);
          const result = success(c, {
            receiptId: "rec" + id,
            created: c.input.rowIds.length,
          });
          receipts.set(id, result);
          if (state.lost) throw new Error("SECRET_CONTENT");
          return result;
        }
      }
    },
    recover: (_, id) => receipts.get(id),
    completed(p, c, r, id) {
      if (r.status === "failed") return !receipts.has(id);
      const o = r.output;
      switch (c.tool) {
        case fields.tool:
          return state.preview === scope(p) && o.previewId === "pv1";
        case copy.tool:
          return artifacts.get(o.artifactId)?.length === o.byteLength;
        case expense.tool:
          return total(c) === o.totalKrw;
        case inspect.tool:
          return (
            !!state.summary &&
            Object.entries(state.summary).every(([k, v]) => o[k] === v)
          );
        case apply.tool:
          return (
            receipts.get(id)?.output.receiptId === o.receiptId &&
            c.input.rowIds.every((k) => storage.has(k))
          );
      }
    },
  };
  const products = Object.fromEntries(deployment.map((t) => [t.name, adapter]));
  const ex = new BusinessExecutor(host, products, entries);
  const ctx = ex.context();
  return {
    ex,
    ctx,
    host,
    products,
    principal,
    state,
    events,
    calls,
    checks,
    storage,
    receipts,
    artifacts,
    original,
    enabled,
    run: (c, x = ctx) => ex.execute(x, c),
    review: (c = apply) => ex.review(ctx, c),
    approve: (c = apply) => ex.review(ctx, c).confirm(),
  };
}
