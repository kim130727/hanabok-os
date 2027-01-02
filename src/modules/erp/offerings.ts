export const prefix = "/api/v1/erp/offerings/";
export function weekOf(day: string) {
  const d = new Date(day + "T00:00:00Z");
  d.setUTCDate(d.getUTCDate() - d.getUTCDay());
  return d.toISOString().slice(0, 10);
}
export const categories = [
  "십일조",
  "감사헌금",
  "선교헌금",
  "지정헌금",
  "외부전달",
  "참가비",
  "판매대금",
  "이자",
];
export const kinds = ["교인", "방문자", "외부 개인", "기업", "단체"] as const;
export type Rights = { view: boolean; enter: boolean; edit: boolean; refund: boolean; close: boolean };
export type MemberRef = { id: number; name: string };
export type Donor = { id: string; name: string; kind: (typeof kinds)[number]; memberId?: number };
export type Entry = {
  date: string;
  service: string;
  method: "현금" | "계좌";
  payer: string;
  external: string;
  amount: number;
  anonymous: boolean;
};
export type Source = { digest: string; sheet: string; row: number };
export type Staged = Entry & { source: Source; error?: string; candidates?: string[] };
export type Preview = { rows: Staged[]; digest: string };
export type Income = { year: number; version: number; line: number; report: string; name: string };
export type Distribution = {
  id: string;
  original: number;
  type: string;
  eligibility?: "검토 대기" | "제외";
  amount: number;
  purpose: string;
  fund?: number;
  budget?: Income;
  origin?: string;
};
export type Event = {
  actor: number;
  at: string;
  reason: string;
  action: string;
  donor?: string;
  amount?: number;
  date?: string;
  id?: string;
  reversed?: { allocation: string; amount: number }[];
};
export type RecordRow = Entry & {
  id: string;
  church: string;
  source?: Source;
  parent?: string;
  transferred: number;
  returned: number;
  allocations: Distribution[];
  events: Event[];
  candidates: string[];
  status: "확인 대기" | "확인 완료" | "보류";
  donor?: string;
  review?: Event;
  ambiguous?: boolean;
  correction?: string;
  receipt: "검토 대기" | "개인 발급 제외" | "정정 대기";
};
export function net(r: RecordRow) {
  return r.amount - r.transferred - r.returned;
}
export function remaining(r: RecordRow) {
  return net(r) - r.allocations.reduce((s, a) => s + a.amount, 0);
}
export type Summary = {
  gross: number;
  returned: number;
  net: number;
  unassigned: number;
  allocated: number;
  cash: number;
  bank: number;
  byService: Record<string, number>;
  byType: Record<string, number>;
  byFund: Record<string, number>;
  byBudget: Record<string, number>;
  other: number;
};
export type Closing = {
  week: string;
  revision: number;
  event: Event;
  summary: Summary;
  rows: RecordRow[];
  reopen?: Event;
};
export type View = {
  church: string;
  revision: number;
  week: string;
  rights: Rights;
  types: string[];
  rows: RecordRow[];
  members: MemberRef[];
  donors: Donor[];
  income: Income[];
  funds: { id: number; name: string }[];
  summary: Summary;
  history: Closing[];
  closed: boolean;
};
