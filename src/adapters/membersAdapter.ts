import { assertLocalChurch } from "../local/localWorkspaceStore";
import { reviewImport } from "./importReview";
import {
  collection,
  doc,
  getDocs,
  serverTimestamp,
  setDoc,
  updateDoc,
} from "firebase/firestore";
import type {
  AttendanceSessionItem,
  ChurchGroupItem,
  HouseholdItem,
  MemberDetail,
  MemberItem,
  MembersListResponse,
  MembersWorkspacePort,
  OrgTreeNode,
  PastoralCareItem,
} from "../modules/members/contracts/workspace";
import { loadLocalWorkspace, updateLocalWorkspace } from "../local/localWorkspaceStore";
import { tenantCollectionPath, type TenantFirebaseBundle } from "../tenant/firebasePool";
import type { ChurchTenantConfig } from "../tenant/types";

function makeDemoMembers(tenant: ChurchTenantConfig): MemberDetail[] {
  return [
    {
      id: 1,
      member_no: `${tenant.id.toUpperCase()}-001`,
      user_id: null,
      name: "김은혜",
      status: "ACTIVE",
      status_label: "등록교인",
      position: "집사",
      gender: "F",
      birth_date: "1986-04-12",
      phone: "010-1234-5678",
      email: "grace@example.org",
      address: "서울시 송파구",
      is_minor: false,
      registered_at: "2021-03-07",
      note: "찬양팀 봉사",
      households: [],
      groups: [],
      departments: [],
      histories: [],
      educations: [],
    },
    {
      id: 2,
      member_no: `${tenant.id.toUpperCase()}-002`,
      user_id: null,
      name: "이믿음",
      status: "NEWCOMER",
      status_label: "새가족",
      position: "성도",
      gender: "M",
      birth_date: "1992-09-21",
      phone: "010-9876-5432",
      email: "faith@example.org",
      address: "서울시 강동구",
      is_minor: false,
      registered_at: "2026-11-15",
      note: "새가족반 수료 중",
      households: [],
      groups: [],
      departments: [],
      histories: [],
      educations: [],
    },
  ];
}

let nextImportId = 0;

export function createTenantMembersPort(
  tenant: ChurchTenantConfig,
  firebase: TenantFirebaseBundle | null,
): MembersWorkspacePort {
  const isLocal = Boolean(tenant.isDemo);
  if (firebase && firebase.tenantId !== tenant.id) throw new Error("다른 교회의 교적 요청입니다.");
  if (isLocal) assertLocalChurch(tenant.id);
  const boundWorkspace = isLocal ? loadLocalWorkspace() : undefined;
  function checkWorkspace() {
    if (isLocal && boundWorkspace !== loadLocalWorkspace()) throw new Error("로컬 작업 공간이 변경되었습니다.");
  }
  let members: MemberDetail[] = isLocal ? loadLocalWorkspace().members.items : [];
  let attendance: AttendanceSessionItem[] = isLocal ? loadLocalWorkspace().members.attendance : [];
  let pastoral: PastoralCareItem[] = isLocal ? loadLocalWorkspace().members.pastoral : [];
  let households: HouseholdItem[] = isLocal ? loadLocalWorkspace().members.households : [];
  let groups: ChurchGroupItem[] = isLocal ? loadLocalWorkspace().members.groups : [];
  let orgNodes: OrgTreeNode[] = isLocal ? loadLocalWorkspace().members.orgNodes : [];
  let nextId = 100;
  let importSequence = 0;
  let pending: { ws: ReturnType<typeof loadLocalWorkspace>; review: Awaited<ReturnType<typeof reviewImport>> } | undefined;

  function syncLocal() {
    if (!isLocal) return;
    checkWorkspace();
    updateLocalWorkspace((ws) => {
      ws.members = {
        items: members,
        attendance,
        pastoral,
        households,
        groups,
        orgNodes,
      };
    });
  }

  const colMembers = tenantCollectionPath(tenant, "members");

  async function loadMembersFromFirestore(): Promise<MemberDetail[]> {
    if (isLocal) {
      const ws = loadLocalWorkspace().members;
      members = ws.items;
      attendance = ws.attendance;
      pastoral = ws.pastoral;
      households = ws.households;
      groups = ws.groups;
      orgNodes = ws.orgNodes;
      return members;
    }
    if (!firebase) {
      throw new Error("교회 데이터베이스가 연결되지 않았습니다.");
    }
    const snap = await getDocs(collection(firebase.db, colMembers));
    const loaded: MemberDetail[] = [];
    snap.forEach((d) => {
      const raw = d.data();
      const id = typeof raw.numericId === "number" ? raw.numericId : Number(d.id) || ++nextId;
      loaded.push({
        id,
        member_no: String(raw.memberNo ?? `M-${id}`),
        user_id: null,
        name: String(raw.name ?? "이름 없음"),
        status: (raw.status as MemberItem["status"]) ?? "ACTIVE",
        status_label: String(raw.statusLabel ?? raw.status ?? "등록교인"),
        position: String(raw.position ?? "성도"),
        gender: (raw.gender as MemberItem["gender"]) ?? "U",
        birth_date: typeof raw.birthDate === "string" ? raw.birthDate : null,
        phone: String(raw.phone ?? ""),
        email: String(raw.email ?? ""),
        address: String(raw.address ?? ""),
        is_minor: Boolean(raw.isMinor),
        registered_at: typeof raw.registeredAt === "string" ? raw.registeredAt : null,
        note: String(raw.note ?? ""),
        households: [],
        groups: [],
        departments: [],
        histories: [],
        educations: [],
      });
    });
    members = loaded;
    return loaded;
  }

  return {
    async listMembers(params): Promise<MembersListResponse> {
      checkWorkspace();
      const all = await loadMembersFromFirestore();
      let filtered = [...all];
      if (params?.q) {
        const kw = params.q.toLowerCase();
        filtered = filtered.filter(
          (m) =>
            m.name.toLowerCase().includes(kw) ||
            m.member_no.toLowerCase().includes(kw) ||
            (m.phone ?? "").includes(kw),
        );
      }
      if (params?.status) {
        filtered = filtered.filter((m) => m.status === params.status);
      }
      return {
        can_manage: true,
        can_import: isLocal,
        summary: {
          total_members: all.length,
          active_members: all.filter((m) => m.status === "ACTIVE").length,
          newcomers: all.filter((m) => m.status === "NEWCOMER").length,
          households: households.length,
          groups: groups.length,
        },
        pagination: {
          page: params?.page ?? 1,
          page_size: params?.page_size ?? 50,
          total: filtered.length,
        },
        members: filtered,
      };
    },

    async getMemberDetail(memberId) {
      checkWorkspace();
      const found = members.find((m) => m.id === memberId);
      if (!found) throw new Error(`교인(${memberId})을 찾을 수 없습니다.`);
      return found;
    },

    async createMember(input) {
      checkWorkspace();
      if (isLocal) {
        await loadMembersFromFirestore();
        nextId = members.reduce((max, m) => Math.max(max, m.id), nextId);
        const numbers = new Set(members.map(m => m.member_no));
        while (numbers.has(tenant.id.toUpperCase() + "-" + String(nextId + 1).padStart(3, "0"))) nextId++;
      }
      const id = ++nextId;
      const created: MemberDetail = {
        id,
        member_no: `${tenant.id.toUpperCase()}-${String(id).padStart(3, "0")}`,
        user_id: null,
        name: input.name,
        status: (input.status as MemberItem["status"]) ?? "ACTIVE",
        status_label: input.status ?? "등록교인",
        position: input.position ?? "성도",
        gender: (input.gender as MemberItem["gender"]) ?? "U",
        birth_date: input.birth_date ?? null,
        phone: input.phone ?? "",
        email: input.email ?? "",
        address: input.address ?? "",
        is_minor: Boolean(input.is_minor),
        registered_at: input.registered_at ?? new Date().toISOString().slice(0, 10),
        note: input.note ?? "",
        households: [],
        groups: [],
        departments: [],
        histories: [],
        educations: [],
      };
      members = [created, ...members];
      syncLocal();

      if (firebase && !tenant.isDemo) {
        await setDoc(doc(firebase.db, colMembers, String(id)), {
          numericId: id,
          memberNo: created.member_no,
          name: created.name,
          status: created.status,
          position: created.position,
          gender: created.gender,
          birthDate: created.birth_date,
          phone: created.phone,
          email: created.email,
          address: created.address,
          isMinor: created.is_minor,
          registeredAt: created.registered_at,
          note: created.note,
          updatedAt: serverTimestamp(),
        });
      }

      return created;
    },

    async updateMember(memberId, input) {
      checkWorkspace();
      const idx = members.findIndex((m) => m.id === memberId);
      if (idx === -1) throw new Error(`교인(${memberId})을 찾을 수 없습니다.`);
      const updated: MemberDetail = {
        ...members[idx],
        ...input,
        status: (input.status as MemberItem["status"]) ?? members[idx].status,
        gender: (input.gender as MemberItem["gender"]) ?? members[idx].gender,
      };
      members[idx] = updated;
      syncLocal();

      if (firebase && !tenant.isDemo) {
        await updateDoc(doc(firebase.db, colMembers, String(memberId)), {
          name: updated.name,
          status: updated.status,
          position: updated.position,
          phone: updated.phone,
          email: updated.email,
          address: updated.address,
          note: updated.note,
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return updated;
    },

    async stageImport(file) {
      checkWorkspace();
      if (isLocal) assertLocalChurch(tenant.id);
      if (!isLocal) throw new Error("서버 교적 가져오기는 지원하지 않습니다.");
      const ws = loadLocalWorkspace();
      const id = ++nextImportId;
      importSequence = id;
      pending = undefined;
      const review = await reviewImport(file, id, ws.members.items);
      if (id !== importSequence || ws !== loadLocalWorkspace()) throw new Error("다시 검사하세요.");
      pending = { ws, review };
      return structuredClone(review.batch);
    },

    async applyImport(batchId) {
      checkWorkspace();
      if (!isLocal || !pending || pending.ws !== loadLocalWorkspace() || pending.review.batch.id !== batchId) {
        throw new Error("일치하는 미반영 사전 검사 결과가 없습니다.");
      }
      const { ws, review } = pending;
      pending = undefined;
      const items = ws.members.items;
      const candidates = review.pending(items);
      const numbers = new Set([...items.map(m => m.member_no), ...candidates.map(row => row.member_no)]);
      nextId = items.reduce((max, m) => Math.max(max, m.id), nextId);
      const additions = candidates.map((data): MemberDetail => {
        const id = ++nextId;
        let memberNo = data.member_no || tenant.id.toUpperCase() + "-" + String(id).padStart(3, "0");
        if (!data.member_no) while (numbers.has(memberNo)) memberNo += "-1";
        numbers.add(memberNo);
        return {
          id, member_no: memberNo, name: data.name, user_id: null,
          status: data.status, status_label: data.status === "ACTIVE" ? "등록교인" : data.status,
          phone: data.phone ?? "", email: data.email ?? "", address: data.address ?? "",
          position: data.position || "성도", gender: "U", birth_date: null, is_minor: false,
          registered_at: new Date().toISOString().slice(0, 10), note: "",
          households: [], groups: [], departments: [], histories: [], educations: [],
        };
      });
      if (additions.length) {
        updateLocalWorkspace(current => {
          members = current.members.items = [...additions, ...items];
        });
      }
      return { created: additions.length, skipped: review.batch.summary.total_rows - additions.length };
    },

    async listAttendance() {
      checkWorkspace();
      return attendance;
    },

    async createAttendance(input) {
      checkWorkspace();
      const type = input.session_type ?? "WORSHIP";
      attendance = [
        {
          id: ++nextId,
          title: input.title,
          event_date: input.event_date ?? new Date().toISOString().slice(0, 10),
          session_type: type,
          session_type_label: type,
          present_count: input.records.filter((r) => r.status === "PRESENT").length,
          total_count: input.records.length,
        },
        ...attendance,
      ];
      syncLocal();
    },

    async listPastoralCare() {
      checkWorkspace();
      return pastoral;
    },

    async createPastoralCare(input) {
      checkWorkspace();
      const m = members.find((item) => item.id === input.member_id);
      const careType = input.care_type ?? "VISIT";
      const visibility = input.visibility ?? "MINISTRY_STAFF";
      pastoral = [
        {
          id: ++nextId,
          member_id: input.member_id,
          member_name: m?.name ?? "성도",
          care_type: careType,
          care_type_label: careType,
          visibility,
          visibility_label: visibility,
          event_date: input.event_date ?? new Date().toISOString().slice(0, 10),
          protected_note: input.protected_note,
        },
        ...pastoral,
      ];
      syncLocal();
    },

    async listHouseholds() {
      checkWorkspace();
      return households;
    },

    async createHousehold(input) {
      checkWorkspace();
      const created: HouseholdItem = {
        id: ++nextId,
        display_name: input.display_name,
        household_no: input.household_no ?? `H-${nextId}`,
        address: input.address ?? "",
        member_count: 0,
      };
      households = [created, ...households];
      syncLocal();
      return created;
    },

    async listGroups() {
      checkWorkspace();
      return groups;
    },

    async createGroup(input) {
      checkWorkspace();
      const groupType = input.group_type ?? "CELL";
      const created: ChurchGroupItem = {
        id: ++nextId,
        name: input.name,
        group_type: groupType,
        group_type_label: groupType,
        department_id: input.department_id ?? null,
        member_count: 0,
      };
      groups = [created, ...groups];
      syncLocal();
      return created;
    },

    async listOrgTree() {
      checkWorkspace();
      return orgNodes;
    },

    async createOrgNode(input) {
      checkWorkspace();
      const node: OrgTreeNode = {
        id: ++nextId,
        name: input.name,
        parent_id: input.parent_id ?? null,
        member_ids: [],
      };
      orgNodes = [...orgNodes, node];
      syncLocal();
      return node;
    },
  };
}
