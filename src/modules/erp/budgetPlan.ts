export type Direction = "INCOME" | "EXPENSE";
export const fields = ["closed", "previous", "forecast", "budget"] as const;
export type Field = (typeof fields)[number];
export type Amounts = Record<Field, number | null>;
export function headings(year: number) {
  return {
    closed: year - 2 + " 결산",
    previous: year - 1 + " 예산",
    forecast: year - 1 + " 결산예상",
    budget: year + " 예산안",
  };
}
export function change({ previous, budget }: Amounts) {
  if (previous === null || budget === null) return { delta: null, rate: "미입력" };
  const delta = budget - previous;
  return {
    delta,
    rate: previous === 0 ? (budget ? "신규" : "변동 없음") : ((100 * delta) / previous).toFixed(2) + "%",
  };
}
export type Mapping = {
  header?: number;
  item?: string;
  department?: string;
  columns?: Partial<Record<Field | "actual", string>>;
  totals?: Record<string, string>;
  direction?: Direction;
  organization?: string;
  unit?: "원" | "만원";
};
export interface Template {
  name: string;
  ledger: string;
  fund: string;
  accounts: Record<Direction, string>;
  sheets: Record<string, Mapping>;
  // Stable source key (sheet name + row), independent of the display name.
  links: Record<
    string,
    Partial<Pick<PlanLine, "organization" | "department" | "item" | "account" | "report">>
  >;
}
export const standardTemplate: Template = {
  name: "위원회형",
  ledger: "일반회계",
  fund: "일반기금",
  accounts: { INCOME: "헌금수입", EXPENSE: "일반지출" },
  sheets: {},
  links: {},
};
export type PlanLine = Amounts & {
  key: string;
  sheet: string;
  row: number;
  direction: Direction;
  organization: string;
  department: string;
  item: string;
  account: string;
  report: string;
  actual: number | null;
};
export type Totals = Record<Field, number>;
export function sum(lines: PlanLine[]): Totals {
  const result = { closed: 0, previous: 0, forecast: 0, budget: 0 };
  for (const line of lines)
    for (const key of fields) {
      result[key] += line[key] ?? 0;
      if (!Number.isSafeInteger(result[key])) throw Error("합계가 원 단위 정수 범위를 초과합니다.");
    }
  return result;
}
export function report(lines: PlanLine[]) {
  const groups = new Map<string, PlanLine[]>();
  for (const line of lines) {
    const key = line.direction + " · " + line.report;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(line);
  }
  return Array.from(groups, ([name, rows]) => ({ name, ...sum(rows) }));
}
export interface Preview {
  filename: string;
  year: number;
  digest: string;
  lines: PlanLine[];
  errors: string[];
  sheets: {
    name: string;
    title: string;
    unit: string;
    header: number;
    merges: string[];
    formulas: number[];
    years: number[];
  }[];
  checks: {
    sheet: string;
    row: number;
    label: string;
    original: Amounts;
    calculated: Totals;
    difference: Amounts;
  }[];
}
export type Organization={id:number;name:string;committee:string;from:string;to?:string};
export interface Plan {
  review?:{status:"제출"|"반려"|"검토"|"승인";unit:string;actor:number};
  transfers?:{from:string;to:string;amount:number;reason:string}[];
  organizationHistory?:Organization[];
  id: string;
  church: string;
  year: number;
  revision: number;
  kind: "BASE" | "SUPPLEMENT";
  status: "DRAFT" | "CONFIRMED";
  parent?: string;
  versionId?: number;
  template: Template;
  lines: PlanLine[];
  source: Pick<Preview, "digest" | "filename" | "year">;
  events: {
    at: string;
    actor: number;
    reason: string;
    changes: { key: string; before: PlanLine; after: PlanLine }[];
  }[];
}
export type Rights = { view: boolean; edit: boolean; approve: boolean };
export type PlanList = {
  pending?: Preview;
  church: string;
  rights: Rights;
  plans: Plan[];
  template: Template;
  templateRevision: number;
};
