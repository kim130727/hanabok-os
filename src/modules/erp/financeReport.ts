import { weekOf } from "./offerings";
export const financePath = "/api/v1/erp/finance/";
export type Movement = {
  id: string;
  date: string;
  kind: "기금 대체" | "계좌 이동" | "기금 사용" | "외부 대체";
  amount: number;
  from: number;
  to?: number;
  reason: string;
  actor: number;
};
export type Trace = {
  key: string;
  date: string;
  kind: string;
  amount: number;
  income: number;
  expense: number;
  fund: number;
  department: string;
  source: string;
  entry?: string;
  week?: number;
  allocation?: string;
  version?: number;
  line?: number;
  related?: string;
  bank?: string;
};
export type Fund = {
  id: number;
  name: string;
  opening: number;
  increase: number;
  used: number;
  incoming: number;
  outgoing: number;
  ending: number;
};
export type Budget = {
  id: number;
  code: string;
  direction: string;
  name: string;
  department: string;
  org: string;
  approved: number;
  reserved: number;
  executed: number;
  available: number;
};
export type PublicReport = {
  year: number;
  month: number;
  edition: number;
  income: number;
  expense: number;
  balance: number;
  budget: number;
};
export type Report = PublicReport & {
  church: string;
  version: number;
  traces: Trace[];
  funds: Fund[];
  budgets: Budget[];
  issues: string[];
  valid: number;
  pending: number;
  entries: number;
  bank: number;
  difference: number;
  fundGap: number;
  actor: number;
  created: string;
  cancelable: { key: string; amount: number }[];
};
export type BookView = {
  publicOnly: boolean;
  canClose: boolean;
  canEdit: boolean;
  current?: Report;
  published?: PublicReport;
  history: { edition: number; income: number; expense: number; active: boolean; reason?: string }[];
  locked: boolean;
  reopen?: string;
  carry?: number;
};
export const titles = [
  "재정 총괄표",
  "수입·지출 상세표",
  "예산 대비 집행표",
  "부서·위원회별 집행표",
  "기금별 잔액 보고서",
  "월별 재정 추이",
  "연간 결산 보고서",
  "공동의회 공개용 요약표",
];
export type Table = { title: string; caption: string; headers: string[]; rows: (string | number)[][] };
export function publicReport(r: PublicReport): PublicReport {
  const { year, month, edition, income, expense, balance, budget } = r;
  return { year, month, edition, income, expense, balance, budget };
}
export function reportTable(r: Report | PublicReport, index: number, department = "", fund = ""): Table {
  const title = titles[index],
    period = r.year + "년 " + (r.month ? r.month + "월" : "연간");
  const caption = period + (r.edition ? " · 확정 " + r.edition : " · 검토 중") + " · 원";
  if (index === 7)
    return {
      title,
      caption,
      headers: ["예산", "수입", "지출", "수지 차액"],
      rows: [[r.budget, r.income, r.expense, r.balance]],
    };
  if (!("traces" in r)) throw Error("내부 보고서 권한 필요");
  const flows = r.traces.filter(
    (t) => (!department || t.department === department) && (!fund || String(t.fund) === fund),
  );
  const budgets = r.budgets.filter((b) => !department || department === b.department);
  const funds = r.funds.filter((f) => !fund || String(f.id) === fund);
  const sum = (rows: Trace[], k: "income" | "expense") => rows.reduce((s, t) => s + t[k], 0);
  const income = sum(flows, "income"),
    expense = sum(flows, "expense");
  const rate = (a: number, b: number) => (b ? ((100 * a) / b).toFixed(1) + "%" : "—");
  const table = (headers: string[], rows: Table["rows"]): Table => ({
    title,
    caption:
      caption +
      " · 예산 " +
      r.version +
      (department ? " · " + department : "") +
      (fund ? " · 기금 " + fund : ""),
    headers,
    rows,
  });
  switch (index) {
    case 0:
      return table(
        ["항목", "금액"],
        [
          ["수입", income],
          ["지출", expense],
          ["수지 차액", income - expense],
          ["유효 발급 (별도)", r.valid],
          ["처리 중 (별도)", r.pending],
        ],
      );
    case 1:
      return table(
        ["일자", "구분", "부서", "수입", "지출", "원거래", "전표"],
        flows.map((t) => [
          t.date,
          t.kind,
          t.department,
          t.income,
          t.expense,
          t.source,
          t.entry ?? "누락",
        ]),
      );
    case 2:
      return table(
        ["부서", "비목", "승인", "예약", "집행", "가용", "집행률"],
        budgets.map((b) => [
          b.department,
          b.name,
          b.approved,
          b.reserved,
          b.executed,
          b.available,
          rate(b.executed, b.approved),
        ]),
      );
    case 3:
      return table(
        ["위원회", "부서", "예산", "집행", "잔액", "집행률"],
        Array.from(new Set(budgets.map((b) => JSON.stringify([b.org, b.department]))), (key) => {
          const [org, dep] = JSON.parse(key);
          const rows = budgets.filter(
            (b) => b.org === org && b.department === dep && b.direction === "EXPENSE",
          );
          const total = (k: "executed" | "approved" | "available") => rows.reduce((s, b) => s + b[k], 0);
          return [
            org,
            dep,
            total("approved"),
            total("executed"),
            total("available"),
            rate(total("executed"), total("approved")),
          ];
        }),
      );
    case 4:
      return table(
        ["기금", "기초", "증가", "사용", "대체 입", "대체 출", "기말"],
        funds.map((f) => [f.name, f.opening, f.increase, f.used, f.incoming, f.outgoing, f.ending]),
      );
    case 5:
      return table(
        ["월", "수입", "지출", "차액"],
        Array.from({ length: r.month ? 1 : 12 }, (_, i) => {
          const m = r.month || i + 1;
          const monthly = flows.filter((t) => +t.date.slice(5, 7) === m);
          const x = sum(monthly, "income"),
            y = sum(monthly, "expense");
          return [m + "월", x, y, x - y];
        }),
      );
    default:
      return table(
        ["항목", "금액"],
        [
          ["승인 예산", r.budget],
          ["수입", income],
          ["지출", expense],
          ["수지 차액", income - expense],
          ["기말 잔액", funds.reduce((s, f) => s + f.ending, 0)],
        ],
      );
  }
}
export function rollup(traces: Trace[], weekly: boolean) {
  const groups = new Map<string, { income: number; expense: number }>();
  for (const t of traces) {
    const day = weekly ? weekOf(t.date) : t.date;
    const row = groups.get(day) ?? { income: 0, expense: 0 };
    row.income += t.income;
    row.expense += t.expense;
    groups.set(day, row);
  }
  return [...groups].map(([date, r]) => ({ date, ...r }));
}
