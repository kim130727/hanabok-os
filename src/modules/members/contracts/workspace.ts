export type MemberStatus =
  | "ACTIVE"
  | "NEWCOMER"
  | "DORMANT"
  | "TRANSFERRED"
  | "DECEASED"
  | "WITHDRAWN";

export type MemberGender = "U" | "M" | "F";

export type HouseholdRelation = "HEAD" | "SPOUSE" | "CHILD" | "PARENT" | "GUARDIAN" | "OTHER";

export type ChurchGroupType = "CELL" | "PARISH" | "TEAM" | "CLASS";

export type GroupMemberRole = "LEADER" | "SUB_LEADER" | "MEMBER";

export type NewcomerStage = "VISITED" | "EDUCATION" | "REGISTERED" | "GROUP_ASSIGNED";

export type AttendanceSessionType = "WORSHIP" | "CELL" | "EDUCATION";

export type AttendanceStatus = "PRESENT" | "ABSENT" | "LATE" | "EXCUSED";

export type PastoralCareType = "VISIT" | "COUNSELING" | "PRAYER";

export type PastoralVisibility = "PASTOR_ONLY" | "ASSIGNED_ONLY" | "MINISTRY_STAFF";

export type MembershipEventType =
  | "REGISTERED"
  | "BAPTIZED"
  | "CONFIRMED"
  | "POSITION_CHANGED"
  | "TRANSFERRED_IN"
  | "TRANSFERRED_OUT"
  | "STATUS_CHANGED";

export interface MemberItem {
  id: number;
  member_no: string;
  user_id: number | null;
  name: string;
  phone: string;
  email: string;
  position: string;
  status: MemberStatus | string;
  status_label: string;
  gender: MemberGender | string;
  is_minor: boolean;
  registered_at: string | null;
  updated_at?: string;
}

export interface MemberHouseholdLink {
  id: number;
  household_id?: number;
  household_no: string;
  display_name: string;
  relation?: HouseholdRelation | string;
  relation_label: string;
  is_active?: boolean;
}

export interface MemberGroupLink {
  id: number;
  group_id?: number;
  group_name: string;
  group_type?: ChurchGroupType | string;
  role?: GroupMemberRole | string;
  role_label: string;
}

export interface MemberDepartmentLink {
  id: number;
  department_id?: number;
  department_name: string;
  role: string;
  valid_from?: string | null;
  valid_to?: string | null;
}

export interface MembershipHistoryItem {
  id: number;
  event_type?: MembershipEventType | string;
  event_type_label: string;
  event_date: string;
  note: string;
}

export type AbundantLifeStatus = "" | "IN_PROGRESS" | "DONE" | "COMPLETED";

export interface OrgTreeNode {
  id: number;
  parent_id: number | null;
  name: string;
  member_ids: number[];
}

export interface CreateOrgNodeInput {
  parent_id: number | null;
  name: string;
}

export interface AbundantLifeRecord {
  member_id: number;
  member_no: string;
  member_name: string;
  position?: string;
  /** [따]풍삶초 (풍성한 삶의 초대) */
  follower_invite: AbundantLifeStatus;
  /** [따]풍삶첫 (풍성한 삶의 첫걸음) */
  follower_first: AbundantLifeStatus;
  /** [따]풍삶기 (풍성한 삶의 기초) */
  follower_foundation: AbundantLifeStatus;
  /** 이끄미수료 */
  leader_certified: AbundantLifeStatus;
  /** [이]현황 다중 태그 (예: "[이]풍삶초 수료", "[이]풍삶기 1회", "[이]풍삶기 수료") */
  leader_statuses: string[];
  /** 수료년일 자유 기록 */
  completion_dates: string;
  updated_at?: string;
}

export interface UpsertAbundantLifeInput {
  follower_invite?: AbundantLifeStatus;
  follower_first?: AbundantLifeStatus;
  follower_foundation?: AbundantLifeStatus;
  leader_certified?: AbundantLifeStatus;
  leader_statuses?: string[];
  completion_dates?: string;
}

export interface EducationHistoryItem {
  id: number;
  program_name: string;
  completed_date: string | null;
  status: string;
}

export interface NewcomerTrackItem {
  member_id: number;
  stage: NewcomerStage;
  stage_label: string;
  assigned_guide_id: number | null;
  notes: string;
  updated_at: string;
}

export interface MemberDetail extends MemberItem {
  birth_date: string | null;
  address: string;
  note: string;
  households: MemberHouseholdLink[];
  groups: MemberGroupLink[];
  departments: MemberDepartmentLink[];
  histories: MembershipHistoryItem[];
  educations?: EducationHistoryItem[];
  newcomer_track?: NewcomerTrackItem | null;
}

export interface MembersSummary {
  total_members?: number;
  active_members?: number;
  newcomers?: number;
  households?: number;
  groups?: number;
}

export interface MembersListResponse {
  can_manage: boolean;
  can_import: boolean;
  summary: MembersSummary;
  pagination: { page: number; page_size: number; total: number };
  members: MemberItem[];
}

export interface ImportBatchRow {
  id: number;
  row_number: number;
  name: string;
  member_no: string;
  duplicate_member_id: number | null;
  errors: string[];
  resolution: string;
}

export interface ImportBatch {
  id: number;
  filename: string;
  status: string;
  summary: {
    total_rows: number;
    valid_rows: number;
    duplicate_rows: number;
    error_rows: number;
  };
  rows?: ImportBatchRow[];
  created_at?: string;
}

export interface AttendanceSessionItem {
  id: number;
  title: string;
  event_date: string;
  session_type?: AttendanceSessionType | string;
  session_type_label: string;
  present_count: number;
  total_count: number;
}

export interface PastoralCareItem {
  id: number;
  member_id?: number;
  member_name: string;
  care_type?: PastoralCareType | string;
  care_type_label: string;
  visibility?: PastoralVisibility | string;
  visibility_label: string;
  event_date: string;
  protected_note: string;
}

export interface HouseholdItem {
  id: number;
  household_no: string;
  display_name: string;
  address?: string;
  member_count: number;
}

export interface ChurchGroupItem {
  id: number;
  name: string;
  group_type: ChurchGroupType | string;
  group_type_label: string;
  department_id: number | null;
  member_count: number;
}

export interface ListMembersParams {
  q?: string;
  status?: string;
  position?: string;
  department_id?: number;
  page?: number;
  page_size?: number;
}

export interface CreateMemberInput {
  name: string;
  phone?: string;
  email?: string;
  position?: string;
  status?: string;
  gender?: MemberGender | string;
  birth_date?: string | null;
  address?: string;
  is_minor?: boolean;
  registered_at?: string | null;
  note?: string;
}

export interface UpdateMemberInput {
  name?: string;
  phone?: string;
  email?: string;
  position?: string;
  status?: string;
  gender?: MemberGender | string;
  birth_date?: string | null;
  address?: string;
  is_minor?: boolean;
  registered_at?: string | null;
  note?: string;
}

export interface CreateAttendanceInput {
  title: string;
  event_date?: string;
  session_type?: AttendanceSessionType;
  group_id?: number | null;
  records: Array<{ member_id: number; status: AttendanceStatus; note?: string }>;
}

export interface CreatePastoralCareInput {
  member_id: number;
  care_type?: PastoralCareType;
  visibility?: PastoralVisibility;
  event_date?: string;
  protected_note: string;
}

export interface CreateHouseholdInput {
  display_name: string;
  household_no?: string;
  address?: string;
  member_id?: number;
  relation?: HouseholdRelation;
}

export interface CreateChurchGroupInput {
  name: string;
  group_type?: ChurchGroupType;
  department_id?: number | null;
  member_id?: number;
  role?: GroupMemberRole;
}

export interface MembersWorkspacePort {
  listMembers(params?: ListMembersParams): Promise<MembersListResponse>;
  getMemberDetail(memberId: number): Promise<MemberDetail>;
  createMember(input: CreateMemberInput): Promise<MemberDetail>;
  updateMember?(memberId: number, input: UpdateMemberInput): Promise<MemberDetail>;
  addMemberHistory?(
    memberId: number,
    input: { event_type: MembershipEventType; event_date?: string; note?: string },
  ): Promise<MembershipHistoryItem>;
  stageImport(file: File): Promise<ImportBatch>;
  applyImport(batchId: number): Promise<{ created: number; skipped: number }>;
  listAttendance(): Promise<AttendanceSessionItem[]>;
  createAttendance(input: CreateAttendanceInput): Promise<void>;
  listPastoralCare(): Promise<PastoralCareItem[]>;
  createPastoralCare(input: CreatePastoralCareInput): Promise<void>;
  listHouseholds?(): Promise<HouseholdItem[]>;
  createHousehold?(input: CreateHouseholdInput): Promise<HouseholdItem>;
  listGroups?(): Promise<ChurchGroupItem[]>;
  createGroup?(input: CreateChurchGroupInput): Promise<ChurchGroupItem>;
  getNewcomerTrack?(memberId: number): Promise<NewcomerTrackItem>;
  updateNewcomerTrack?(
    memberId: number,
    input: { stage: NewcomerStage; notes?: string; assigned_guide_id?: number | null },
  ): Promise<NewcomerTrackItem>;
  listAbundantLife?(): Promise<AbundantLifeRecord[]>;
  upsertAbundantLife?(memberId: number, input: UpsertAbundantLifeInput): Promise<AbundantLifeRecord>;
  listOrgTree?(): Promise<OrgTreeNode[]>;
  createOrgNode?(input: CreateOrgNodeInput): Promise<OrgTreeNode>;
  renameOrgNode?(nodeId: number, name: string): Promise<OrgTreeNode>;
  deleteOrgNode?(nodeId: number): Promise<void>;
  assignMembersToOrgNode?(
    nodeId: number,
    memberIds: number[],
    mode?: "add" | "remove" | "replace",
  ): Promise<OrgTreeNode>;
}
