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
import type {
  BuildBoundParams,
  prepareTemplateBindings,
} from "../modules/office/adapters/office/templateBinder";

export const preview = "office.preview_fields",
  copy = "office.build_copy";
export type Template = Omit<
  BuildBoundParams,
  "dataJson" | "documentTitle" | "docType"
> & { id: string; version: string; docType: "DOCX" };
type Report = ReturnType<typeof prepareTemplateBindings>["report"];
type Ticket = {
  id: string;
  principal: Principal;
  definition: Template;
  dataJson: Record<string, string>;
  report: Report;
  created: number;
  expires: number;
};
type Artifact = { id: string; title: string; bytes: Uint8Array };
export interface OfficeHost extends Host {
  // Live, read-authorized, per-church definitions supplied only by the web host.
  templates(p: Principal): readonly Template[];
  previewMs: number;
  measure?(
    stage: "preview" | "build" | "reopen",
    ms: number,
    bytes?: number,
  ): void;
}
const reserved = new Set([
  "__proto__",
  "prototype",
  "constructor",
  "schemaJson",
  "bindingsJson",
  "templateName",
  "churchName",
  "docType",
  "documentTitle",
  "dataJson",
]);
function dataFor(t: Template, input: Inputs[typeof preview]) {
  const data: Record<string, string> = Object.create(null);
  for (const { key, value } of input.fields) {
    if (
      !Object.hasOwn(t.schemaJson.properties, key) ||
      reserved.has(key) ||
      Object.hasOwn(data, key) ||
      !value.trim() ||
      /\r(?!\n)/.test(value)
    )
      return;
    data[key] = value;
  }
  return data;
}
const sameOwner = (a: Principal, b: Principal) =>
  a.church === b.church && a.user === b.user && a.session === b.session;
const sameDocument = (a: Principal, b: Principal) =>
  a.document?.id === b.document?.id &&
  a.document?.tab === b.document?.tab &&
  a.document?.version === b.document?.version;
const uuid = () => crypto.randomUUID();

// One instance per review surface. No document, storage, upload or editor port.
export class OfficeSession {
  readonly executor: BusinessExecutor;
  #ticket?: Ticket;
  #artifact?: Artifact;
  #busy = false;
  #generation = 0;
  #timer?: ReturnType<typeof setTimeout>;
  #problem?: { key: string; message: string; owner: Principal };
  constructor(
    private readonly host: OfficeHost,
    deployment?: readonly unknown[],
  ) {
    const office: Product = {
      check: (p, c) => this.#check(p, c),
      run: (p, c) => this.#run(p, c),
      completed: (p, c, r) => this.#completed(p, c, r),
    };
    this.executor = new BusinessExecutor(
      host,
      { [preview]: office, [copy]: office },
      deployment,
    );
  }
  clear() {
    this.#generation++;
    clearTimeout(this.#timer);
    this.#ticket = undefined;
    this.#artifact = undefined;
    this.#problem = undefined;
  }
  #live(name: typeof preview | typeof copy) {
    const ctx = this.executor.context();
    if (!this.executor.list(ctx).some((t) => t.name === name)) return;
    const p = this.host.resolve();
    if (
      p?.document?.id &&
      p.document.tab &&
      p.document.version &&
      p.permissions.includes("office.read")
    )
      return structuredClone(p);
  }
  templates() {
    const p = this.#live(preview);
    return p
      ? structuredClone(
          this.host.templates(p).filter((t) => t.docType === "DOCX"),
        )
      : [];
  }
  #definition(p: Principal) {
    const options = this.host
      .templates(p)
      .filter(
        (t) =>
          t.id === p.document?.id &&
          t.version === p.document.version &&
          t.docType === "DOCX",
      );
    if (options.length === 1) return structuredClone(options[0]);
  }
  #status(p: Principal, t: Ticket): Code | undefined {
    if (!sameOwner(p, t.principal) || !p.permissions.includes("office.read"))
      return "FORBIDDEN";
    if (
      !sameDocument(p, t.principal) ||
      this.host.now() >= t.expires ||
      this.#ticket !== t
    )
      return "STALE";
    if (p.epoch !== t.principal.epoch) return "FORBIDDEN";
    const def = this.#definition(p);
    if (!def) return "FORBIDDEN";
    if (JSON.stringify(def) !== JSON.stringify(t.definition)) return "STALE";
  }
  #check(p: Principal, c: Command) {
    if (!p.document?.tab || !p.permissions.includes("office.read"))
      return "FORBIDDEN" as const;
    if (c.tool === preview) {
      if (c.input.templateId !== p.document.id) return "FORBIDDEN" as const;
      if (c.input.templateVersion !== p.document.version)
        return "STALE" as const;
      if (!this.#definition(p)) return "FORBIDDEN" as const;
      if (
        !Number.isSafeInteger(this.host.previewMs) ||
        this.host.previewMs <= 0 ||
        this.host.previewMs > 2147483647
      )
        return "UNSUPPORTED" as const;
    } else if (c.tool === copy) {
      const ticket = this.#ticket;
      if (!ticket || ticket.id !== c.input.previewId) return "STALE" as const;
      const reason = this.#status(p, ticket);
      if (reason) {
        if (sameOwner(p, ticket.principal)) this.clear();
        return reason;
      }
      if (this.#artifact) return "CONFLICT" as const;
      if (/[\u0000-\u001f]/.test(c.input.title))
        return "INVALID_INPUT" as const;
    } else return "UNSUPPORTED" as const;
    return this.#busy
      ? ("CONFLICT" as const)
      : { revision: p.document.version };
  }
  #access(
    name: typeof preview | typeof copy,
    prior: Principal,
    generation: number,
  ): Code | undefined {
    const p = this.#live(name);
    if (!p || !sameOwner(p, prior) || p.epoch !== prior.epoch)
      return "FORBIDDEN";
    if (this.#generation !== generation || !sameDocument(prior, p))
      return "STALE";
  }
  async #run(p: Principal, c: Command): Promise<Result> {
    this.#busy = true;
    if (c.tool === preview) this.clear();
    const generation = this.#generation;
    try {
      const binder =
        await import("../modules/office/adapters/office/templateBinder");
      const started = performance.now();
      if (c.tool === preview) {
        const blocked = this.#access(preview, p, generation);
        if (blocked) return failure(c, blocked);
        const def = this.#definition(p);
        if (!def) return failure(c, "FORBIDDEN");
        const dataJson = dataFor(def, c.input);
        if (!dataJson) return failure(c, "INVALID_INPUT");
        let report: Report;
        try {
          report = binder.prepareTemplateBindings({ ...def, dataJson }).report;
        } catch {
          // Only publish a trusted field label, never the thrown text or user data.
          const bad = Object.entries(def.schemaJson.properties).find(
            ([key, spec]) => {
              // Some product format errors omit the field label. Isolate the field with the same validator.
              try {
                binder.prepareTemplateBindings({
                  docType: def.docType,
                  dataJson,
                  schemaJson: {
                    type: "object",
                    required: def.schemaJson.required?.filter((k) => k === key),
                    properties: { [key]: spec },
                  },
                  bindingsJson: { [key]: def.bindingsJson[key] },
                });
                return false;
              } catch {
                return true;
              }
            },
          );
          this.#problem = {
            owner: p,
            key: bad?.[0] ?? "",
            message: bad
              ? (bad[1].title || bad[0]) + " 항목의 필수값과 형식을 확인하세요."
              : "양식의 바인딩과 입력 형식을 확인하세요.",
          };
          return failure(c, "INVALID_INPUT");
        }
        const fieldCount = report.filter((x) => x.source === "input").length;
        if (fieldCount !== c.input.fields.length)
          return failure(c, "INVALID_INPUT");
        const created = this.host.now(),
          expires = Math.min(p.expires, created + this.host.previewMs);
        const id = uuid();
        this.#ticket = {
          id,
          principal: p,
          definition: def,
          dataJson,
          report,
          created,
          expires,
        };
        this.#timer = setTimeout(() => this.clear(), expires - created);
        (this.#timer as unknown as { unref?: () => void }).unref?.();
        this.host.measure?.("preview", performance.now() - started);
        return {
          ...header(c),
          status: "succeeded",
          output: { previewId: id, fieldCount },
        };
      }
      if (c.tool !== copy) return failure(c, "UNSUPPORTED");
      const ticket = this.#ticket;
      if (!ticket || ticket.id !== c.input.previewId)
        return failure(c, "STALE");
      const blocked =
        this.#access(copy, p, generation) ?? this.#status(p, ticket);
      if (blocked) return failure(c, blocked);
      const { bytes } = await binder.buildBoundOfficeBinary({
        ...ticket.definition,
        dataJson: ticket.dataJson,
        documentTitle: c.input.title,
      });
      if (!bytes?.byteLength) return failure(c, "DEPENDENCY_FAILED");
      this.host.measure?.("build", performance.now() - started, bytes.length);
      const reopen = performance.now();
      const { verifyCopy } = await import("./verifyCopy");
      verifyCopy(bytes, c.input.title, ticket.report);
      this.host.measure?.("reopen", performance.now() - reopen);
      const stale =
        this.#access(copy, p, generation) ?? this.#status(p, ticket);
      if (stale) return failure(c, stale);
      const id = uuid();
      this.#artifact = { id, title: c.input.title, bytes };
      return {
        ...header(c),
        status: "succeeded",
        output: { artifactId: id, byteLength: bytes.byteLength },
      };
    } catch {
      this.clear();
      return failure(c, "DEPENDENCY_FAILED");
    } finally {
      this.#busy = false;
    }
  }
  #completed(p: Principal, c: Command, r: Result) {
    if (r.status === "failed") return true;
    const t = this.#ticket;
    if (r.status !== "succeeded" || !t || this.#status(p, t)) return false;
    if (c.tool === preview)
      return (
        t.id === r.output.previewId &&
        t.report.filter((x) => x.source === "input").length ===
          r.output.fieldCount
      );
    const a = this.#artifact;
    return (
      c.tool === copy &&
      !!a &&
      t.id === c.input.previewId &&
      a.id === r.output.artifactId &&
      a.title === c.input.title &&
      a.bytes.byteLength === r.output.byteLength
    );
  }
  async submit(
    tool: typeof preview | typeof copy,
    input: Inputs[typeof preview] | Inputs[typeof copy],
  ) {
    return this.executor.execute(this.executor.context(), {
      tool,
      input,
      version: release,
      requestId: uuid(),
    });
  }
  problem() {
    const p = this.#live(preview),
      issue = this.#problem;
    if (
      p &&
      issue &&
      sameOwner(p, issue.owner) &&
      sameDocument(p, issue.owner) &&
      p.epoch === issue.owner.epoch &&
      this.#definition(p)
    )
      return { key: issue.key, message: issue.message };
  }
  report(id: string) {
    const p = this.#live(preview),
      t = this.#ticket;
    if (p && t && t.id === id && !this.#status(p, t))
      return structuredClone(t.report);
  }
  artifact(id: string) {
    const p = this.#live(copy),
      t = this.#ticket,
      a = this.#artifact;
    if (p && t && a && a.id === id && !this.#status(p, t))
      return structuredClone(a);
  }
}
