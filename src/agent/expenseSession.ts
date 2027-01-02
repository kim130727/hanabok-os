import { expenseAmounts } from "../modules/erp/expenseAmounts";
import {
  BusinessExecutor,
  type Host,
  type Principal,
  type Product,
} from "./executor";
import {
  failure,
  header,
  release,
  type Code,
  type Command,
  type Inputs,
  type Result,
} from "./contract";

export const expenseTool = "erp.preview_expense";
type Input = Inputs[typeof expenseTool];
type Allocation = { budget_line_id: number; amount: number };
export type ExpenseForm = {
  budget_version_id: number;
  department_id: number;
  title: string;
  lines: Allocation[];
};
type Dimension = {
  church: string;
  year: number;
  versionId: number;
  departmentId: number;
};
export type BudgetScope = Dimension & {
  yearStatus: string;
  versionStatus: string;
  selectedVersionId: number;
  budgetRevision: string;
  organizationRevision: string;
  canCreate: boolean;
  departments: {
    id: number;
    name: string;
    active: boolean;
    allowed: boolean;
  }[];
  lines: (Dimension & {
    id: number;
    name: string;
    direction: string;
    active: boolean;
  })[];
};
export interface ExpenseHost extends Host {
  // Current authenticated budget and organization projection. Never inferred from model input.
  budget(p: Principal): BudgetScope | undefined;
  // Optional read-only refresh; must publish its latest projection before resolving.
  refresh?(p: Principal): Promise<void>;
}
const validId = (v: number) => Number.isSafeInteger(v) && v > 0;
function view(p: Principal, b?: BudgetScope) {
  if (!b || p.church !== b.church || b.canCreate !== true) return "FORBIDDEN";
  const departments = b.departments.filter((d) => d.id === b.departmentId);
  if (departments.length !== 1 || departments[0].allowed !== true)
    return "FORBIDDEN";
  if (
    ![b.year, b.versionId, b.departmentId].every(validId) ||
    b.yearStatus !== "ACTIVE" ||
    !["APPROVED", "ACTIVE"].includes(b.versionStatus) ||
    b.selectedVersionId !== b.versionId ||
    !b.budgetRevision?.trim() ||
    !b.organizationRevision?.trim() ||
    departments[0].active !== true
  )
    return "STALE";
  const lines = b.lines.filter(
    (l) =>
      l.church === p.church &&
      l.departmentId === b.departmentId &&
      l.year === b.year &&
      l.versionId === b.versionId &&
      l.active === true &&
      l.direction === "EXPENSE" &&
      validId(l.id),
  );
  if (!lines.length || new Set(lines.map((l) => l.id)).size !== lines.length)
    return "STALE";
  return {
    year: b.year,
    versionId: b.versionId,
    departmentId: b.departmentId,
    department: departments[0].name,
    lines: lines.map((l) => ({ id: l.id, name: l.name })),
  };
}
function check(
  p: Principal,
  b: BudgetScope | undefined,
  input: Input,
): Code | undefined {
  const v = view(p, b);
  if (typeof v === "string" || !b) return typeof v === "string" ? v : "STALE";
  if (v.departmentId !== input.departmentId) return "FORBIDDEN";
  if (v.versionId !== input.budgetVersionId) return "STALE";
  const seen = new Set<number>();
  for (const { budgetLineId: id } of input.lines) {
    if (seen.has(id)) return "INVALID_INPUT";
    seen.add(id);
    if (v.lines.some((l) => l.id === id)) continue;
    const line = b.lines.find((l) => l.id === id);
    if (
      line &&
      (line.church !== p.church || line.departmentId !== b.departmentId)
    )
      return "FORBIDDEN";
    return line?.direction === "INCOME" ? "INVALID_INPUT" : "STALE";
  }
}
function stamp(p: Principal, b: BudgetScope) {
  return JSON.stringify([
    p.church,
    p.user,
    p.session,
    p.epoch,
    p.expires,
    b.budgetRevision,
    b.organizationRevision,
    view(p, b),
  ]);
}
type Evidence = {
  requestId: string;
  revision: string;
  form: ExpenseForm;
  total: number;
};

// One ephemeral review surface. No HTTP client, ledger, approval or payment port.
export class ExpenseSession {
  readonly executor: BusinessExecutor;
  #generation = 0;
  #last?: Evidence;
  #busy = false;
  #revision?: string;
  #view = 0;
  constructor(
    private readonly host: ExpenseHost,
    deployment?: readonly unknown[],
  ) {
    const product: Product = {
      check: (p, c) => {
        if (c.tool !== expenseTool) return "UNSUPPORTED";
        if (this.#busy) return "CONFLICT";
        const b = host.budget(p);
        const blocked = check(p, b, c.input);
        if (blocked || !b) return blocked ?? "STALE";
        return { revision: b.budgetRevision };
      },
      run: (p, c) => this.#run(p, c),
      completed: (p, c, r) => {
        if (r.status === "failed") return true;
        if (c.tool !== expenseTool || r.status !== "succeeded") return false;
        const a = this.#last,
          b = host.budget(p);
        return (
          !!a &&
          !!b &&
          a.requestId === c.requestId &&
          a.revision === stamp(p, b) &&
          a.total === r.output.totalKrw &&
          a.form.lines.length === r.output.lineCount
        );
      },
    };
    this.executor = new BusinessExecutor(
      host,
      { [expenseTool]: product },
      deployment,
    );
  }
  clear() {
    this.#generation++;
    this.#last = undefined;
  }
  #current() {
    const ctx = this.executor.context();
    if (!this.executor.list(ctx).some((t) => t.name === expenseTool)) return;
    const p = this.host.resolve();
    if (!p) return;
    const b = this.host.budget(p),
      v = view(p, b);
    if (!b || typeof v === "string") return;
    return { projection: v, revision: stamp(p, b) };
  }
  selection() {
    const state = this.#current();
    if (this.#revision !== state?.revision) {
      this.clear();
      this.#view++;
      this.#revision = state?.revision;
    }
    if (state) return { ...state.projection, viewId: this.#view };
  }
  reviewed() {
    const a = this.#last;
    if (!a) return;
    if (a.revision !== this.#current()?.revision) {
      this.clear();
      return;
    }
    return {
      form: structuredClone(a.form),
      lineCount: a.form.lines.length,
      totalKrw: a.total,
    };
  }
  async submit(input: Input) {
    if (!this.#busy) this.clear();
    return this.executor.execute(this.executor.context(), {
      tool: expenseTool,
      version: release,
      requestId: crypto.randomUUID(),
      input,
    });
  }
  async #run(p: Principal, c: Command): Promise<Result> {
    if (c.tool !== expenseTool) return failure(c, "UNSUPPORTED");
    this.clear();
    this.#busy = true;
    const generation = this.#generation;
    try {
      const initial = this.host.budget(p);
      if (!initial) return failure(c, "STALE");
      const revision = stamp(p, initial);
      await this.host.refresh?.(structuredClone(p));
      const live = this.host.resolve();
      if (
        !live ||
        live.church !== p.church ||
        live.session !== p.session ||
        live.user !== p.user ||
        live.epoch !== p.epoch ||
        !live.permissions.includes("erp.draft") ||
        live.expires <= this.host.now()
      )
        return failure(c, "FORBIDDEN");
      if (
        !this.executor
          .list(this.executor.context())
          .some((t) => t.name === expenseTool)
      )
        return failure(c, "UNSUPPORTED");
      const b = this.host.budget(live);
      const blocked = check(live, b, c.input);
      if (blocked) return failure(c, blocked);
      if (generation !== this.#generation || !b || stamp(live, b) !== revision)
        return failure(c, "STALE");
      const i = c.input;
      const form: ExpenseForm = {
        budget_version_id: i.budgetVersionId,
        department_id: i.departmentId,
        title: i.title.trim(),
        lines: i.lines.map(({ budgetLineId, amountKrw }) => ({
          budget_line_id: budgetLineId,
          amount: amountKrw,
        })),
      };
      let total: number;
      try {
        total = expenseAmounts(form).total;
      } catch {
        return failure(c, "INVALID_INPUT");
      }
      this.#revision = revision;
      this.#last = { requestId: c.requestId, revision, form, total };
      return {
        ...header(c),
        status: "succeeded",
        output: { totalKrw: total, lineCount: form.lines.length },
      };
    } finally {
      this.#busy = false;
    }
  }
}
