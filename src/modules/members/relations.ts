import type { Query } from "./configuration";
export const relationKinds = {
  code: "기준코드",
  profile: "교적",
  family: "세대",
  org: "조직",
  seat: "소속",
  stop: "종료",
} as const;
export type Kind = keyof typeof relationKinds;
export const columns = {
  kind: "유형",
  ref: "기록ID",
  member: "성도ID",
  home: "세대ID",
  head: "세대주ID",
  relation: "관계",
  org: "조직ID",
  parent: "상위조직ID",
  category: "분류",
  name: "명칭",
  path: "조직경로",
  role: "역할",
  title: "직책",
  from: "시작일",
  until: "종료일",
  reason: "변경사유",
  previous: "이전기록ID",
  church: "교회ID",
  status: "상태",
  position: "직분",
  number: "교적번호",
} as const;
export type Input = Partial<Record<keyof typeof columns, string>>;
export type SourceOptions = {
  system: string;
  sheet?: number;
  header?: number;
  start?: number;
};
export type Review = {
  token: string;
  total: number;
  added: number;
  same: number;
  sheets: string[];
  issues: { line: number; ref: string; reason: string }[];
};
export type Detail = {
  id: number;
  ref?: string;
  member?: number;
  head?: number;
  home?: string;
  organization?: string;
  path?: string;
  role?: string;
  title?: string;
  from: string;
  until?: string;
  reason?: string;
  by?: string;
  at?: string;
  kind: Kind;
  name?: string;
  category?: string;
  system?: string;
  source?: string;
  sheet?: string;
  line?: number;
  active: boolean;
};
export type Filter = {
  date: string;
  member?: number;
  home?: string;
  organization?: string;
  status?: string;
  position?: string;
  unassigned?: boolean;
  search?: string;
};
export type Snapshot = {
  people: {
    id: number;
    name: string;
    status: string;
    position?: string;
    number?: string;
    source?: string;
    system?: string;
  }[];
  items: Detail[];
  units: {
    id: string;
    name: string;
    count: number;
    category: string;
    source?: string;
    system?: string;
    ref?: string;
  }[];
  households: { id: string; count: number; source?: string; system?: string }[];
  batches: { id: string; at: string; count: number; reverted: boolean }[];
  unresolved: { member: number; kind: string }[];
};
export interface RelationPort {
  view(q: Query, filter: Filter): Promise<Snapshot>;
  preview(
    q: Query,
    source: File | Input[],
    options: SourceOptions,
  ): Promise<Review>;
  apply(q: Query, token: string): Promise<{ id: string; added: number }>;
  undo(q: Query, id: string): Promise<void>;
}
export const localDate = () =>
  new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Seoul" }).format(
    new Date(),
  );
