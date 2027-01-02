import tool from "../../docs/agent/schemas/tool.schema.json";
import command from "../../docs/agent/schemas/command.schema.json";
import result from "../../docs/agent/schemas/result.schema.json";
import catalog from "../../docs/agent/examples/catalog.json";

export const release = "0.1.0";
export const writeTool = "members.apply_import";
export type Inputs = {
  "office.preview_fields": {
    templateId: string;
    templateVersion: string;
    fields: { key: string; value: string }[];
  };
  "office.build_copy": { previewId: string; title: string };
  "erp.preview_expense": {
    budgetVersionId: number;
    departmentId: number;
    title: string;
    lines: { budgetLineId: number; amountKrw: number }[];
  };
  "members.inspect_import": { fileRef: string };
  "members.apply_import": {
    batchId: string;
    batchVersion: string;
    rowIds: string[];
  };
};
export type Name = keyof Inputs;
export type Tool = Readonly<
  Omit<(typeof catalog)[number], "name" | "runtime" | "effect"> & {
    name: Name;
    runtime: "web" | "server";
    effect: "local" | "preview" | "write";
  }
>;
export type Header = { version: string; requestId: string; tool: Name };
export type Command = {
  [K in Name]: Header & {
    tool: K;
    input: Inputs[K];
  } & (K extends typeof writeTool
      ? { approvalRef: string; idempotencyKey: string }
      : unknown);
}[Name];
export type Registration = Extract<Command, { tool: typeof writeTool }>;
export type Code =
  | "INVALID_INPUT"
  | "UNSUPPORTED"
  | "FORBIDDEN"
  | "STALE"
  | "CONFLICT"
  | "DEPENDENCY_FAILED"
  | "CANCELLED";
export type Result = Header &
  (
    | { status: "succeeded"; output: Record<string, string | number> }
    | { status: "failed"; error: Code }
    | { status: "unknown"; operationId: string }
  );
export class BoundaryError extends Error {
  constructor() {
    super("Invalid business command");
  }
}
export function header(c: Header): Header {
  return { version: c.version, requestId: c.requestId, tool: c.tool };
}
export function failure(c: Header, error: Code): Result {
  return { ...header(c), status: "failed", error };
}

// Closed subset used by the bundled v0.1 schemas. Reject unsupported schema changes.
type Schema = {
  type?: string;
  const?: unknown;
  enum?: unknown[];
  oneOf?: Schema[];
  properties?: Record<string, Schema>;
  required?: string[];
  additionalProperties?: boolean;
  items?: Schema;
  minItems?: number;
  maxItems?: number;
  uniqueItems?: boolean;
  minimum?: number;
  maximum?: number;
  minLength?: number;
  maxLength?: number;
  pattern?: string;
};
const keywords = new Set(
  "$schema title type const enum oneOf properties required additionalProperties items minItems maxItems uniqueItems minimum maximum minLength maxLength pattern".split(
    " ",
  ),
);
function valid(s: Schema, v: unknown): boolean {
  if (Object.keys(s).some((k) => !keywords.has(k))) return false;
  if (s.oneOf) return s.oneOf.filter((x) => valid(x, v)).length === 1;
  if ("const" in s) return s.const === v;
  if (s.enum) return s.enum.includes(v);
  switch (s.type) {
    case "boolean":
      return typeof v === "boolean";
    case "integer":
      return (
        typeof v === "number" &&
        Number.isSafeInteger(v) &&
        v >= (s.minimum ?? -Infinity) &&
        v <= (s.maximum ?? Infinity)
      );
    case "string": {
      if (typeof v !== "string" || v.length > 2 * (s.maxLength ?? Infinity))
        return false;
      const n = Array.from(v).length;
      return (
        n >= (s.minLength ?? 0) &&
        n <= (s.maxLength ?? Infinity) &&
        (!s.pattern || new RegExp(s.pattern).test(v))
      );
    }
    case "array":
      return (
        Array.isArray(v) &&
        v.length >= (s.minItems ?? 0) &&
        v.length <= (s.maxItems ?? Infinity) &&
        Array.from(v).every((x) => valid(s.items!, x)) &&
        (!s.uniqueItems || new Set(v).size === v.length)
      );
    case "object": {
      if (
        !v ||
        typeof v !== "object" ||
        Array.isArray(v) ||
        s.additionalProperties !== false ||
        !s.properties
      )
        return false;
      return (
        !!s.required?.every((k) => Object.hasOwn(v, k)) &&
        Object.entries(v).every(
          ([k, x]) =>
            Object.hasOwn(s.properties!, k) && valid(s.properties![k], x),
        )
      );
    }
    default:
      return false;
  }
}
export function registry(entries: readonly unknown[] = catalog) {
  const tools = new Map<Name, Tool>();
  for (const raw of entries) {
    const t = structuredClone(raw) as Tool;
    if (!valid(tool as unknown as Schema, t) || tools.has(t.name))
      throw new BoundaryError();
    tools.set(t.name, Object.freeze(t));
  }
  return tools;
}
export function parse(raw: unknown): Command {
  let c: Command;
  try {
    c = structuredClone(raw) as Command;
  } catch {
    throw new BoundaryError();
  }
  // Validate a version-mismatch envelope against the known shape before negotiation.
  if (
    !c ||
    typeof c.version !== "string" ||
    !/^\d{1,8}\.\d{1,8}\.\d{1,8}$/.test(c.version) ||
    !valid(command as unknown as Schema, { ...c, version: release })
  )
    throw new BoundaryError();
  if (c.tool === writeTool) c.input.rowIds.sort();
  return c;
}
export function matches(c: Command, r: unknown): r is Result {
  if (!valid(result as unknown as Schema, r)) return false;
  const x = r as Result;
  return (
    x.version === c.version && x.requestId === c.requestId && x.tool === c.tool
  );
}
