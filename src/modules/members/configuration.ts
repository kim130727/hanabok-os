import type { ImportBatch, MemberItem } from "./contracts/workspace";

export const features = {
  directory: "교인 명부",
  family: "가정",
  group: "목장",
  department: "부서·조직",
  attendance: "출석",
  visit: "심방",
  counsel: "상담",
  education: "교육·양육",
} as const;
export const fields = {
  name: "이름",
  member_no: "교인번호",
  phone: "연락처",
  email: "이메일",
  position: "직분",
  group: "목장",
  department: "부서",
} as const;
export const roles = {
  admin: "교회 관리자",
  pastor: "교역자",
  clerk: "교적 담당자",
  leader: "부서·목장 담당자",
  member: "일반 교인",
  none: "미배정 사용자",
} as const;
export type Feature = keyof typeof features;
export type Field = keyof typeof fields;
export type Role = keyof typeof roles;
export type Mode = "enabled" | "archive" | "off";
export type Rule = "required" | "optional" | "hidden" | "readonly" | "detail";
export type Scope = "all" | "assigned" | "self" | "none";
export type Data = Partial<
  Pick<MemberItem, Exclude<Field, "group" | "department">> & {
    group: string;
    department: string;
  }
>;
export type Row = {
  id: number;
  revision: number;
  values: Data;
  summary?: string;
};
export interface Grant {
  allowed: Feature[];
  scope: Scope;
  organization?: string;
  create: boolean;
  edit: boolean;
  export: boolean;
  hidden: Field[];
}
export interface Settings {
  churchId: string;
  version: number;
  title: string;
  term: string;
  leader: string;
  categories: string[];
  cardOnly: Feature[];
  modules: Record<Feature, Mode>;
  fields: Record<Field, Rule>;
  grants: Record<Role, Grant>;
}
export type Stamp = {
  version: number;
  at: string;
  by: string;
  restoredFrom?: number;
};
export interface Access {
  churchId: string;
  version: number;
  title: string;
  term: string;
  leader: string;
  categories: string[];
  menus: Feature[];
  cards: Feature[];
  archives: Feature[];
  fields: Record<Field, Rule>;
  grant: Grant;
  management?: {
    config: Settings;
    limits: Record<Role, Grant>;
    history: Stamp[];
  };
}
export interface Query {
  churchId: string;
  version: number;
  feature: Feature;
  person?: number;
  archive?: boolean;
  search?: string;
  id?: number;
}
export interface ChurchPort {
  history?: import("./history").HistoryPort;
  relations?: import("./relations").RelationPort;
  migration?: import("./migration").MigrationPort;
  readonly sessionKey: string;
  readonly churchId: string;
  subscribe(onChange: () => void): () => void;
  load(): Promise<Access>;
  list(q: Query): Promise<Row[]>;
  exportRows(q: Query): Promise<Row[]>;
  write(q: Query, values: Data, revision?: number): Promise<number>;
  preview(
    next: Settings,
  ): Promise<{
    missing: Partial<Record<Field, number>>;
    affected: Partial<Record<Feature, number>>;
  }>;
  save(next: Settings): Promise<Access>;
  restore(version: number, expected: number): Promise<Access>;
  review(q: Query, file: File): Promise<ImportBatch>;
  apply(q: Query, batch: number): Promise<{ created: number; skipped: number }>;
}
