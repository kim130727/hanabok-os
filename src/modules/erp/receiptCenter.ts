export const base = "/api/v1/erp/receipts/";
export const format = "TEST-ONLY/H04D/1";
export const watermark = "테스트용 · 제출 및 증빙 효력 없음";
export type Role = "review" | "approve" | "self";
export type Policy = {
  issuer: string;
  name: string;
  manager: string;
  verified: boolean;
  evidence: string;
  rule: string;
  form: string;
  version: number;
  actor: number;
  at: string;
};
export type Decision = "대상" | "제외" | "보류";
export type Application = "미신청" | "접수" | "보완 요청" | "처리 완료";
export type Phase =
  "승인" | "자료 생성" | "결과 대기" | "발급 완료" | "오류" | "정정 대기" | "취소" | "재검토";
export type Audit = {
  at: string;
  actor: number;
  action: string;
  key: string;
  reason: string;
  before?: number;
  after?: number;
  proof?: string;
};
export type Item = {
  key: string;
  source: string;
  origin: string;
  donor?: string;
  date: string;
  type: string;
  amount: number;
  original: number;
  returned: number;
  returns: string[];
  closing: number;
  stamp: string;
  decision: Decision;
  reason: string;
  blocked: boolean;
  application: Application;
  message: string;
  valid: number;
  pending: number;
  available: number;
  status: Phase | "검토 대기";
  previous?: string;
  purpose: string;
  candidates: number;
  unassigned: number;
};
export type Issue = {
  id: string;
  key: string;
  source: string;
  origin: string;
  donor: string;
  amount: number;
  original: number;
  originalDonor: string;
  basis: number;
  stamp: string;
  phase: Phase;
  channel: "종이" | "전자" | "모의";
  batch?: string;
  external?: string;
  change?: { kind: "정정" | "취소"; amount: number; donor: string; stamp: string; actor: number };
};
export type Batch = {
  id: string;
  year: number;
  issuer: string;
  form: string;
  rule: string;
  version: number;
  actor: number;
  at: string;
  count: number;
  total: number;
  ids: string[];
};
export type Center = {
  church: string;
  year: number;
  issuer: string;
  issuers: string[];
  role: Role;
  revision: string;
  policies: Policy[];
  items: Item[];
  issues: Issue[];
  batches: Batch[];
  audit: Audit[];
};
export const metrics = {
  amount: "전체 순수납",
  target: "발급 대상",
  excluded: "제외",
  hold: "보류",
  valid: "유효 발급",
  pending: "처리 중",
  available: "추가 발급 가능",
  open: "미처리 건수",
};
export type Metric = keyof typeof metrics;
export function metric(i: Item, k: Metric) {
  switch (k) {
    case "target":
      return i.decision === "대상" ? i.amount : 0;
    case "excluded":
      return i.decision === "제외" ? i.amount : 0;
    case "hold":
      return i.decision === "보류" ? i.amount : 0;
    case "open":
      return Number(
        i.status === "정정 대기" ||
          i.pending > 0 ||
          i.available > 0 ||
          (i.decision === "보류" && i.amount > 0),
      );
    default:
      return i[k];
  }
}
export function totals(items: Item[]) {
  return Object.fromEntries(
    (Object.keys(metrics) as Metric[]).map((k) => [k, items.reduce((s, i) => s + metric(i, k), 0)]),
  ) as Record<Metric, number>;
}
