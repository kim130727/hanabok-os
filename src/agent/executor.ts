import {
  BoundaryError,
  failure,
  header,
  matches,
  parse,
  registry,
  writeTool,
  type Code,
  type Command,
  type Name,
  type Registration,
  type Result,
  type Tool,
} from "./contract";

export type Principal = {
  church: string;
  user: string;
  session: string;
  expires: number;
  permissions: readonly string[];
  runtime: "web" | "server";
  // Host advances this epoch on session, tenant or permission changes.
  epoch: string;
  canQuery: boolean;
  document?: { id: string; tab: string; version: string };
};
export type Scope = Readonly<
  Pick<
    Principal,
    "church" | "user" | "session" | "epoch" | "runtime" | "document"
  >
>;
declare const brand: unique symbol;
export type TrustedContext = { readonly [brand]: true };
type Check =
  { revision: string; eligible?: string[]; excluded?: string[] } | Code;
export interface Product {
  // Synchronous access + domain preflight. No mutation. Use opaque target IDs.
  check(p: Principal, c: Command): Check;
  // Start with an atomic domain check. Never enqueue an unchecked deferred write.
  run(p: Principal, c: Command, operationId: string): Promise<unknown>;
  // Verify against actual product evidence, including proof of no write for failed.
  completed(p: Principal, c: Command, r: Result, operationId: string): boolean;
  recover?(p: Principal, id: string): unknown;
}
export type Audit = {
  time: number;
  church: string;
  user: string;
  tool: Name;
  version: string;
  requestId: string;
  operationId: string;
  approved: boolean;
  status: Result["status"] | "started" | "approved";
  error?: Code;
  count?: number;
};
export interface Host {
  // In server mode this must consult the live authenticated session, not request JSON.
  resolve(): Principal | undefined;
  now(): number;
  enabled(church: string, tool: Tool): boolean;
  ttlMs?: number;
  audit(event: Audit): boolean;
}
export type Products = Partial<Record<Name, Product>>;
type Review = {
  church: string;
  batchId: string;
  batchVersion: string;
  selected: string[];
  excluded: string[];
};
type Approval = {
  binding: string;
  revision: string;
  expires: number;
  scope: string;
  ttl: number;
};
type Operation = {
  id: string;
  church: string;
  user: string;
  command: Registration;
  binding: string;
  result: Result;
  running: boolean;
};
// A malformed product rejection must never propagate arbitrary text to the UI or audit.
const safeCode = (code: Code): Code =>
  [
    "INVALID_INPUT",
    "UNSUPPORTED",
    "FORBIDDEN",
    "STALE",
    "CONFLICT",
    "DEPENDENCY_FAILED",
    "CANCELLED",
  ].includes(code)
    ? code
    : "DEPENDENCY_FAILED";
const id = () => crypto.randomUUID();
const identity = (p: Scope) =>
  JSON.stringify([p.church, p.user, p.session, p.runtime]);
const scope = (p: Principal) =>
  JSON.stringify([identity(p), p.epoch, [...p.permissions].sort(), p.document]);
const binding = (c: Registration) =>
  JSON.stringify([
    c.version,
    c.tool,
    c.input.batchId,
    c.input.batchVersion,
    c.input.rowIds,
    c.idempotencyKey,
  ]);
function eligible(check: Exclude<Check, string>, c: Registration) {
  return (
    !!check.eligible &&
    !!check.excluded &&
    c.input.rowIds.every(
      (r) => check.eligible!.includes(r) && !check.excluded!.includes(r),
    )
  );
}
function completedShape(c: Command, r: Result) {
  if (r.status !== "succeeded") return r.status === "failed";
  const o = r.output;
  switch (c.tool) {
    case "office.preview_fields":
      return o.fieldCount === c.input.fields.length;
    case "office.build_copy":
      return Number(o.byteLength) > 0;
    case "erp.preview_expense":
      return (
        o.lineCount === c.input.lines.length &&
        o.totalKrw === c.input.lines.reduce((a, l) => a + l.amountKrw, 0)
      );
    case "members.inspect_import":
      return (
        o.total === Number(o.valid) + Number(o.duplicate) + Number(o.invalid)
      );
    case writeTool:
      return o.created === c.input.rowIds.length;
  }
}
// One trusted host instance per local execution domain. No HTTP or model entry point.
export class BusinessExecutor {
  readonly #catalog: Map<Name, Tool>;
  readonly #sessions = new WeakMap<TrustedContext, string>();
  readonly #approvals = new Map<string, Approval>();
  readonly #operations = new Map<string, Operation>();
  readonly #keys = new Map<string, Operation>();
  // A lost response cannot be bypassed by changing the key or selecting an overlapping subset.
  readonly #pendingRows = new Map<string, string>();
  #rows(church: string, c: Registration) {
    return c.input.rowIds.map((row) =>
      JSON.stringify([church, c.input.batchId, row]),
    );
  }
  #finish(op: Operation, result: Result) {
    op.result = result;
    if (result.status !== "unknown") {
      for (const row of this.#rows(op.church, op.command)) {
        if (this.#pendingRows.get(row) === op.id) this.#pendingRows.delete(row);
      }
    }
  }
  readonly #products: Products;
  constructor(
    private readonly host: Host,
    products: Products,
    entries?: readonly unknown[],
  ) {
    this.#catalog = registry(entries);
    this.#products = { ...products };
  }
  context(): TrustedContext {
    const ctx = Object.freeze({}) as TrustedContext;
    const p = this.host.resolve();
    if (p) this.#sessions.set(ctx, scope(p));
    return ctx;
  }
  #current(ctx: TrustedContext) {
    const p = this.host.resolve();
    if (
      p?.church &&
      p.user &&
      p.session &&
      p.epoch &&
      Number.isFinite(p.expires) &&
      p.expires > this.host.now() &&
      this.#sessions.get(ctx) === scope(p)
    )
      return structuredClone(p);
  }
  #active(t: Tool, church: string) {
    const ttl = this.host.ttlMs;
    return (
      t.enabled &&
      this.host.enabled(church, t) &&
      typeof this.#products[t.name]?.check === "function" &&
      typeof this.#products[t.name]?.run === "function" &&
      typeof this.#products[t.name]?.completed === "function" &&
      (!t.requiresConfirmation || (Number.isSafeInteger(ttl) && ttl! > 0))
    );
  }
  #gate(ctx: TrustedContext, t: Tool): Principal | Code {
    const p = this.#current(ctx);
    if (!p) return "FORBIDDEN";
    if (!this.#active(t, p.church)) return "UNSUPPORTED";
    if (!p.permissions.includes(t.permission)) return "FORBIDDEN";
    if (t.runtime !== p.runtime) return "UNSUPPORTED";
    if (t.owner === "office" && !p.document) return "FORBIDDEN";
    return p;
  }
  list(ctx: TrustedContext) {
    return [...this.#catalog.values()].filter((t) => {
      try {
        return typeof this.#gate(ctx, t) !== "string";
      } catch {
        return false;
      }
    });
  }
  #audit(
    p: Principal,
    c: Command,
    operationId: string,
    approved: boolean,
    event: Pick<Audit, "status" | "error" | "count">,
  ) {
    try {
      return (
        this.host.audit({
          ...header(c),
          church: p.church,
          user: p.user,
          time: this.host.now(),
          operationId,
          approved,
          ...event,
        }) === true
      );
    } catch {
      return false;
    }
  }
  // Only the trusted review screen receives confirm. No command can create an approval.
  review(
    ctx: TrustedContext,
    request: {
      requestId: string;
      input: Registration["input"];
      idempotencyKey: string;
    },
  ) {
    const c = parse({
      requestId: request.requestId,
      version: "0.1.0",
      tool: writeTool,
      input: request.input,
      idempotencyKey: request.idempotencyKey,
      approvalRef: "pending",
    }) as Registration;
    const t = this.#catalog.get(writeTool);
    if (!t) throw new BoundaryError();
    const verify = () => {
      const p = this.#gate(ctx, t);
      if (typeof p === "string") throw new Error(p);
      let target: Check;
      try {
        target = this.#products[writeTool]!.check(
          structuredClone(p),
          structuredClone(c),
        );
      } catch {
        throw new Error("DEPENDENCY_FAILED");
      }
      if (typeof target === "string") throw new Error(safeCode(target));
      if (!target.revision || !eligible(target, c)) throw new Error("CONFLICT");
      return { p, target };
    };
    const { p, target } = verify(),
      ttl = this.host.ttlMs!;
    const summary: Review = {
      church: p.church,
      batchId: c.input.batchId,
      batchVersion: c.input.batchVersion,
      selected: [...c.input.rowIds],
      excluded: [
        ...target.excluded!,
        ...target.eligible!.filter((r) => !c.input.rowIds.includes(r)),
      ],
    };
    Object.freeze(summary.selected);
    Object.freeze(summary.excluded);
    Object.freeze(summary);
    let used = false;
    return {
      summary,
      belongsTo: (current: TrustedContext) =>
        current === ctx && !!this.#current(current),
      confirm: (): Registration => {
        if (used) throw new Error("FORBIDDEN");
        used = true;
        const current = verify();
        if (
          current.target.revision !== target.revision ||
          ttl !== this.host.ttlMs
        )
          throw new Error("STALE");
        const ref = id(),
          now = this.host.now();
        for (const [k, v] of this.#approvals)
          if (v.expires <= now) this.#approvals.delete(k);
        if (!this.#audit(p, c, id(), true, { status: "approved" }))
          throw new Error("DEPENDENCY_FAILED");
        this.#approvals.set(ref, {
          scope: scope(p),
          binding: binding(c),
          revision: target.revision,
          expires: Math.min(p.expires, now + ttl),
          ttl,
        });
        return { ...c, approvalRef: ref };
      },
    };
  }
  #verified(p: Principal, c: Command, op: string, raw: unknown) {
    const r = structuredClone(raw);
    if (
      matches(c, r) &&
      completedShape(c, r) &&
      this.#products[c.tool]!.completed(
        structuredClone(p),
        structuredClone(c),
        structuredClone(r),
        op,
      ) === true
    )
      return r;
  }
  #record(p: Principal, c: Command, op: string, approved: boolean, r: Result) {
    return this.#audit(p, c, op, approved, {
      status: r.status,
      ...(r.status === "failed" ? { error: r.error } : {}),
      ...(r.status === "succeeded" && c.tool === writeTool
        ? { count: c.input.rowIds.length }
        : {}),
    });
  }
  async execute(ctx: TrustedContext, raw: unknown): Promise<Result> {
    const c = parse(raw);
    const t = this.#catalog.get(c.tool);
    if (!t) throw new BoundaryError();
    if (t.version !== c.version) return failure(c, "UNSUPPORTED");
    const op = id();
    let p: Principal | undefined,
      record: Operation | undefined,
      approved = false;
    const fail = (code: Code) => {
      const r = failure(c, safeCode(code));
      if (p) this.#record(p, c, op, approved, r);
      return r;
    };
    try {
      const access = this.#gate(ctx, t);
      if (typeof access === "string") {
        p = this.#current(ctx);
        return fail(access);
      }
      p = access;
      const product = this.#products[t.name]!;
      if ("title" in c.input && !c.input.title.trim())
        return fail("INVALID_INPUT");
      const key =
        c.tool === writeTool
          ? JSON.stringify([p.church, p.user, t.name, c.idempotencyKey])
          : "";
      if (c.tool === writeTool) {
        const prior = this.#keys.get(key);
        if (prior) {
          if (!p.canQuery) return fail("FORBIDDEN");
          if (prior.binding !== binding(c)) return fail("CONFLICT");
          const result = await this.getOperation(ctx, prior.id);
          const replay = { ...result, requestId: c.requestId };
          this.#record(p, c, prior.id, false, replay);
          return replay;
        }
      }
      if (
        c.tool === writeTool &&
        this.#rows(p.church, c).some((row) => this.#pendingRows.has(row))
      )
        return fail("CONFLICT");
      const target = product.check(structuredClone(p), structuredClone(c));
      if (typeof target === "string") {
        if (
          c.tool === writeTool &&
          this.#approvals.get(c.approvalRef)?.scope === scope(p)
        )
          this.#approvals.delete(c.approvalRef);
        return fail(target);
      }
      if (!target.revision) return fail("STALE");
      if (c.tool === writeTool) {
        const a = this.#approvals.get(c.approvalRef);
        if (!a || a.scope !== scope(p)) return fail("FORBIDDEN");
        this.#approvals.delete(c.approvalRef);
        if (
          a.expires <= this.host.now() ||
          a.revision !== target.revision ||
          this.host.ttlMs !== a.ttl
        )
          return fail("STALE");
        if (a.binding !== binding(c)) return fail("FORBIDDEN");
        if (!eligible(target, c)) return fail("CONFLICT");
        approved = true;
        if (!this.#audit(p, c, op, true, { status: "started" }))
          return fail("DEPENDENCY_FAILED");
        const live = this.#gate(ctx, t);
        if (typeof live === "string") return fail(live);
        if (a.expires <= this.host.now() || a.ttl !== this.host.ttlMs)
          return fail("STALE");
        const final = product.check(live, structuredClone(c));
        if (typeof final === "string") return fail(final);
        if (final.revision !== a.revision || !eligible(final, c))
          return fail("STALE");
        // Reserve synchronously before adapter entry, including before the first await.
        record = {
          id: op,
          church: p.church,
          user: p.user,
          command: c,
          binding: a.binding,
          running: true,
          result: { ...header(c), status: "unknown", operationId: op },
        };
        this.#keys.set(key, record);
        this.#operations.set(op, record);
        for (const row of this.#rows(p.church, c))
          this.#pendingRows.set(row, op);
      } else {
        const live = this.#gate(ctx, t);
        if (typeof live === "string") return fail(live);
      }
      const response = await product.run(
        structuredClone(p),
        structuredClone(c),
        op,
      );
      const result =
        this.#verified(p, c, op, response) ??
        record?.result ??
        failure(c, "DEPENDENCY_FAILED");
      const logged = this.#record(p, c, op, approved, result);
      if (record && logged) this.#finish(record, result);
      if (!this.#current(ctx)) return failure(c, "FORBIDDEN");
      return structuredClone(record?.result ?? result);
    } catch {
      if (record && p) {
        this.#record(p, c, op, true, record.result);
        return this.#current(ctx)
          ? structuredClone(record.result)
          : failure(c, "FORBIDDEN");
      }
      return fail("DEPENDENCY_FAILED");
    } finally {
      if (record) record.running = false;
    }
  }
  async getOperation(
    ctx: TrustedContext,
    operationId: string,
  ): Promise<Result> {
    const p = this.#current(ctx),
      r = this.#operations.get(operationId),
      t = this.#catalog.get(writeTool);
    // Identical denial for missing, foreign and unreadable operations. No fabricated header.
    if (
      !p ||
      !r ||
      !t ||
      !p.canQuery ||
      !p.permissions.includes(t.permission) ||
      p.runtime !== t.runtime ||
      r.church !== p.church ||
      r.user !== p.user
    )
      throw new Error("FORBIDDEN");
    if (
      !r.running &&
      r.result.status === "unknown" &&
      this.#active(t, p.church)
    ) {
      try {
        const evidence = this.#products[writeTool]?.recover?.(p, r.id);
        if (evidence) {
          const result = this.#verified(p, r.command, r.id, evidence);
          if (result && this.#record(p, r.command, r.id, true, result))
            this.#finish(r, result);
        }
      } catch {
        /* Inconclusive evidence must not release the key. */
      }
    }
    return structuredClone(r.result);
  }
}
