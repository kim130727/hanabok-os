import type { Query } from "./configuration";
export const targets = {
  source: "성도 ID",
  name: "이름",
  member_no: "교적번호",
  position: "직분",
  phone: "연락처",
  email: "이메일",
  status: "상태",
  registered: "등록일",
  birth: "생년월일",
  family: "가정 ID",
  organization: "조직 ID",
  departmentKey: "부서 ID",
  history: "기록 ID",
  date: "일자",
  relation: "관계",
  meeting: "모임",
  attendance: "출석상태",
  author: "작성자",
  assignee: "담당자",
  visibility: "공개범위",
  course: "과정명",
  completion: "수료상태",
  unknown: "미인식",
  skip: "가져오기 제외",
} as const;
export type Target = keyof typeof targets;
export type Options = {
  system: string;
  sheet: number;
  header: number;
  start: number;
  history: boolean;
  encoding?: "auto" | "utf-8" | "euc-kr";
  mapping?: Target[];
  only?: number[];
};
export const kinds = {
  create: "신규",
  change: "변경",
  same: "기존 동일",
  hold: "보류",
  exclude: "제외",
};
export type Kind = keyof typeof kinds;
export type Finding = {
  line: number;
  kind: Kind;
  issues: { column: number; reason: string }[];
  diff: string[];
};
export type Scan = {
  id: string;
  sheets: string[];
  sheet: string;
  headers: string[];
  mapping: Target[];
  warnings: string[];
  rows: Finding[];
  summary: Record<Kind, number>;
  stats: Record<string, number>;
  unknown: number[];
  reused: boolean;
};
export type EventSummary = {
  id: string;
  state: "applied" | "cancelled" | "reverted";
  system: string;
  sheet: string;
  version: number;
  at: string;
  by: string;
  created: number;
  updated: number;
  held: number;
  failed: number;
  skipped: number;
};
export type Receipt = EventSummary & {
  links: { line: number; memberId: number }[];
};
export interface MigrationPort {
  scan(q: Query, file: File, options: Options): Promise<Scan>;
  remember(q: Query, id: string): Promise<void>;
  approve(q: Query, id: string, lines: number[]): Promise<Receipt>;
  cancel(q: Query, id: string): Promise<EventSummary>;
  links(q: Query, id: string): Promise<Receipt["links"]>;
  log(q: Query): Promise<EventSummary[]>;
  reset(q: Query): Promise<void>;
}
export function confirmReceipt(r: Receipt, b: Scan, lines: number[]) {
  const expected = new Set(lines);
  const flags = r as Receipt & {
    success?: boolean;
    ok?: boolean;
    status?: string;
    error?: unknown;
  };
  const count = (kind: Kind) =>
    b.rows.filter((row) => row.kind === kind && expected.has(row.line)).length;
  if (
    !r ||
    flags.ok === false ||
    flags.success === false ||
    flags.error ||
    flags.status !== undefined ||
    !b.id ||
    r.id !== b.id ||
    r.state !== "applied" ||
    !lines.length ||
    expected.size !== lines.length ||
    r.failed !== 0 ||
    r.held !== b.summary.hold ||
    r.created !== count("create") ||
    r.updated !== count("change") ||
    r.created + r.updated !== lines.length ||
    r.skipped !== b.rows.length - r.held - lines.length ||
    !Array.isArray(r.links) ||
    r.links.length !== lines.length ||
    new Set(r.links.map((x) => x.memberId)).size !== lines.length ||
    !r.links.every(
      (x) =>
        Number.isSafeInteger(x.memberId) &&
        x.memberId > 0 &&
        expected.delete(x.line),
    )
  )
    throw Error("반영 결과를 확인할 수 없습니다. 이력을 조회하세요.");
  return r;
}
