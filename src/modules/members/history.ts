import type { Query } from "./configuration";
export const historyTypes = {
  attendance: "출석",
  education: "교육·양육",
  visit: "심방",
  counsel: "상담",
} as const;
export type HistoryType = keyof typeof historyTypes;
export const historyColumns = {
  church: "교회ID",
  record: "기록ID",
  member: "성도ID",
  org: "조직ID",
  date: "일자",
  time: "시각",
  staff: "담당자ID",
  meeting: "모임",
  session: "회차",
  status: "상태",
  course: "과정코드",
  name: "과정명",
  cohort: "기수",
  end: "종료일",
  home: "세대ID",
  visitType: "심방유형",
  participants: "참여자",
  follow: "후속일",
  visibility: "공개범위",
  title: "제목",
  body: "본문",
} as const;
export type HistoryInput = Partial<Record<keyof typeof historyColumns, string>>;
export type HistoryFilter = {
  start?: string;
  end?: string;
  org?: string;
  search?: string;
  status?: string;
  meeting?: string;
  session?: string;
  course?: string;
  cohort?: string;
  page?: number;
};
export type HistoryOptions = {
  system: string;
  sheet?: number;
  header?: number;
  start?: number;
};
export type HistoryReview = {
  token: string;
  added: number;
  same: number;
  sealed: number;
  total: number;
  sheets: string[];
  errors: { line: number; message: string }[];
};
export type Revision = {
  by: string;
  at: string;
  reason: string;
  previous: string;
  next: string;
};
export type HistoryItem = HistoryInput & {
  id: string;
  person: number;
  unit?: string;
  household?: string;
  system: string;
  batch: string;
  changes: Revision[];
};
export type HistoryPage = {
  total: number;
  rows: HistoryItem[];
  counts: Record<string, number>;
  rate: { present: number; recorded: number };
  units: Record<string, { present: number; recorded: number }>;
  unmarked?: number;
  canWrite: boolean;
  canImport: boolean;
  batches: string[];
};
export interface HistoryPort {
  list(q: Query, filter: HistoryFilter): Promise<HistoryPage>;
  review(
    q: Query,
    data: File | HistoryInput[],
    opts: HistoryOptions,
  ): Promise<HistoryReview>;
  apply(
    q: Query,
    token: string,
  ): Promise<{ id: string; added: number; sealed: number }>;
  amend?(
    q: Query,
    id: string,
    version: number,
    value: string,
    reason: string,
  ): Promise<{ id: string; version: number }>;
  undo(q: Query, batch: string): Promise<void>;
  subscribe(fn: () => void): () => void;
}
export async function correctHistory(
  api: HistoryPort,
  q: Query,
  row: HistoryItem,
  value: string,
  reason: string,
) {
  if (!api.amend) throw Error("이 호스트는 이력 수정을 지원하지 않습니다.");
  const result = await api.amend(q, row.id, row.changes.length, value, reason);
  if (
    !result?.id ||
    ("ok" in result && result.ok === false) ||
    ("success" in result && result.success === false) ||
    ("status" in result && result.status !== "SUCCESS") ||
    result.id !== row.id ||
    result.version !== row.changes.length + 1
  )
    throw Error("수정 결과를 확인할 수 없습니다.");
  return result;
}
