import { checkedApply, checkedBatch } from "../importBatch";
import { MembersApiError } from "../contracts/errors";
import type { LinkReviewPort, LinkState, MembersPort, MyMember } from "../contracts/ports";
import type {
  AbundantLifeRecord,
  AttendanceSessionItem,
  ChurchGroupItem,
  CreateAttendanceInput,
  CreateChurchGroupInput,
  CreateHouseholdInput,
  CreateMemberInput,
  CreateOrgNodeInput,
  CreatePastoralCareInput,
  HouseholdItem,
  ImportBatch,
  ListMembersParams,
  MemberDetail,
  MembershipEventType,
  MembershipHistoryItem,
  MembersListResponse,
  MembersWorkspacePort,
  NewcomerStage,
  NewcomerTrackItem,
  OrgTreeNode,
  PastoralCareItem,
  UpdateMemberInput,
  UpsertAbundantLifeInput,
} from "../contracts/workspace";

export type HostApiRequest = <T>(path: string, init?: RequestInit) => Promise<T>;

export interface HostAdapterOptions {
  /** Base path prefix for API endpoints. Defaults to "/api/v1". */
  apiBase?: string;
  /** Optional CSRF token provider for multipart FormData uploads. */
  getCsrfToken?: () => string;
  /** Optional custom fetch implementation (useful for tests). */
  fetchImpl?: typeof fetch;
}

function mapHttpStatusToError(status: number, detail?: string): MembersApiError {
  if (status === 401) {
    return new MembersApiError("UNAUTHORIZED", detail || "로그인이 필요하거나 세션이 만료되었습니다.", 401);
  }
  if (status === 403) {
    return new MembersApiError("FORBIDDEN", detail || "접근 또는 처리 권한이 없습니다.", 403);
  }
  if (status === 404) {
    return new MembersApiError("NOT_FOUND", detail || "요청한 대상을 찾을 수 없습니다.", 404);
  }
  if (status === 409) {
    return new MembersApiError("CONFLICT", detail || "CONFLICT", 409);
  }
  if (status === 400) {
    return new MembersApiError("VALIDATION", detail || "입력값을 확인해 주세요.", 400);
  }
  return new MembersApiError("UNKNOWN", detail || `요청 실패 (${status})`, status);
}

/**
 * Standard host JSON request helper compatible with saenuree3 Django session + CSRF cookies.
 */
export function createDefaultHostApiRequest(options: HostAdapterOptions = {}): HostApiRequest {
  const fetchFn = options.fetchImpl ?? fetch;
  const getCsrf = options.getCsrfToken ?? (() => "");

  return async function hostApiRequest<T>(path: string, init: RequestInit = {}): Promise<T> {
    const method = (init.method || "GET").toUpperCase();
    const headers: Record<string, string> = {
      ...(init.headers as Record<string, string> | undefined),
    };
    if (method !== "GET" && method !== "HEAD") {
      if (!(init.body instanceof FormData)) {
        headers["Content-Type"] = headers["Content-Type"] || "application/json";
      }
      const csrf = getCsrf();
      if (csrf) {
        headers["X-CSRFToken"] = csrf;
      }
    }

    let res: Response;
    try {
      res = await fetchFn(path, {
        credentials: "include",
        ...init,
        headers,
      });
    } catch {
      throw new MembersApiError("NETWORK", "서버 연결에 실패했습니다. 다시 시도해 주세요.");
    }

    const contentType = res.headers.get("content-type") || "";
    if (!contentType.includes("application/json")) {
      if (!res.ok) {
        throw mapHttpStatusToError(res.status);
      }
      throw new MembersApiError("UNKNOWN", "서버 응답을 확인할 수 없습니다. 다시 시도해 주세요.", res.status);
    }

    const payload = (await res.json()) as Record<string, unknown>;
    if (!res.ok) {
      const detail = typeof payload.detail === "string" ? payload.detail : undefined;
      throw mapHttpStatusToError(res.status, detail);
    }
    return payload as T;
  };
}

/**
 * Host adapter for MembersPort (proposed v1 endpoints in HANABOK_API_CONTRACTS.md).
 */
export function createHostMembersPort(
  apiRequest: HostApiRequest,
  options: Pick<HostAdapterOptions, "apiBase"> = {},
): MembersPort {
  const base = (options.apiBase ?? "/api/v1").replace(/\/$/, "");
  return {
    async readMine(): Promise<LinkState> {
      return apiRequest<LinkState>(`${base}/members/me/`);
    },
    async requestLink(): Promise<void> {
      await apiRequest(`${base}/members/link-requests/`, {
        method: "POST",
        body: JSON.stringify({}),
      });
    },
    async changeMyAddress(address: string, expectedUpdatedAt: string): Promise<MyMember> {
      const res = await apiRequest<{ member: MyMember }>(`${base}/members/me/`, {
        method: "PATCH",
        body: JSON.stringify({
          address: address.trim(),
          expected_updated_at: expectedUpdatedAt,
        }),
      });
      return res.member;
    },
  };
}

/**
 * Host adapter for LinkReviewPort (proposed v1 endpoints in HANABOK_API_CONTRACTS.md).
 */
export function createHostLinkReviewPort(
  apiRequest: HostApiRequest,
  options: Pick<HostAdapterOptions, "apiBase"> = {},
): LinkReviewPort {
  const base = (options.apiBase ?? "/api/v1").replace(/\/$/, "");
  return {
    async pending() {
      const res = await apiRequest<{
        requests: { request_id: number; user_id: number; display_name: string }[];
      }>(`${base}/members/link-requests/`);
      return res.requests;
    },
    async decide(requestId, decision) {
      await apiRequest(`${base}/members/link-requests/${requestId}/decision/`, {
        method: "POST",
        body: JSON.stringify(decision),
      });
    },
  };
}

/**
 * Host adapter for MembersWorkspacePort backed by existing saenuree3 /api/v1/members/* endpoints.
 */
export function createHostMembersWorkspacePort(
  apiRequest: HostApiRequest,
  options: HostAdapterOptions = {},
): MembersWorkspacePort {
  const base = (options.apiBase ?? "/api/v1").replace(/\/$/, "");
  const fetchFn = options.fetchImpl ?? fetch;
  const getCsrf = options.getCsrfToken ?? (() => "");

  return {
    async listMembers(params: ListMembersParams = {}): Promise<MembersListResponse> {
      const qs = new URLSearchParams();
      if (params.q?.trim()) qs.set("q", params.q.trim());
      if (params.status) qs.set("status", params.status);
      if (params.position) qs.set("position", params.position);
      if (params.department_id) qs.set("department_id", String(params.department_id));
      if (params.page) qs.set("page", String(params.page));
      if (params.page_size) qs.set("page_size", String(params.page_size));
      const suffix = qs.toString() ? `?${qs.toString()}` : "";
      return apiRequest<MembersListResponse>(`${base}/members/${suffix}`);
    },

    async getMemberDetail(memberId: number): Promise<MemberDetail> {
      const res = await apiRequest<{ member: MemberDetail }>(`${base}/members/${memberId}/`);
      return res.member;
    },

    async createMember(input: CreateMemberInput): Promise<MemberDetail> {
      const res = await apiRequest<{ member: MemberDetail }>(`${base}/members/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
      return res.member;
    },

    async updateMember(memberId: number, input: UpdateMemberInput): Promise<MemberDetail> {
      const res = await apiRequest<{ member: MemberDetail }>(`${base}/members/${memberId}/`, {
        method: "PATCH",
        body: JSON.stringify(input),
      });
      return res.member;
    },

    async addMemberHistory(
      memberId: number,
      input: { event_type: MembershipEventType; event_date?: string; note?: string },
    ): Promise<MembershipHistoryItem> {
      const res = await apiRequest<{ history: MembershipHistoryItem }>(`${base}/members/${memberId}/history/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
      return res.history;
    },

    async stageImport(file: File): Promise<ImportBatch> {
      const form = new FormData();
      form.append("file", file);
      const headers: Record<string, string> = {};
      const csrf = getCsrf();
      if (csrf) headers["X-CSRFToken"] = csrf;

      let res: Response;
      try {
        res = await fetchFn(`${base}/members/imports/`, {
          method: "POST",
          credentials: "include",
          headers,
          body: form,
        });
      } catch {
        throw new MembersApiError("NETWORK", "교적 파일 업로드 연결에 실패했습니다.");
      }
      const json = (await res.json().catch(() => ({}))) as { detail?: string; batch?: ImportBatch };
      if (!res.ok || !json.batch) {
        throw mapHttpStatusToError(res.status, json.detail || "가져오기 스테이징 실패");
      }
      return checkedBatch(json.batch);
    },

    async applyImport(batchId: number): Promise<{ created: number; skipped: number }> {
      if (!Number.isSafeInteger(batchId) || batchId <= 0) throw new Error("배치 ID 오류");
      return checkedApply(await apiRequest<{ created: number; skipped: number }>(
        base + "/members/imports/" + batchId + "/apply/", { method: "POST" },
      ));
    },

    async listAttendance(): Promise<AttendanceSessionItem[]> {
      const res = await apiRequest<{ sessions: AttendanceSessionItem[] }>(`${base}/members/attendance/`);
      return res.sessions;
    },

    async createAttendance(input: CreateAttendanceInput): Promise<void> {
      await apiRequest(`${base}/members/attendance/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
    },

    async listPastoralCare(): Promise<PastoralCareItem[]> {
      const res = await apiRequest<{ cares: PastoralCareItem[] }>(`${base}/members/pastoral-care/`);
      return res.cares;
    },

    async createPastoralCare(input: CreatePastoralCareInput): Promise<void> {
      await apiRequest(`${base}/members/pastoral-care/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
    },

    async listHouseholds(): Promise<HouseholdItem[]> {
      const res = await apiRequest<{ households: HouseholdItem[] }>(`${base}/members/households/`);
      return res.households;
    },

    async createHousehold(input: CreateHouseholdInput): Promise<HouseholdItem> {
      const res = await apiRequest<{ household: HouseholdItem }>(`${base}/members/households/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
      return res.household;
    },

    async listGroups(): Promise<ChurchGroupItem[]> {
      const res = await apiRequest<{ groups: ChurchGroupItem[] }>(`${base}/members/groups/`);
      return res.groups;
    },

    async createGroup(input: CreateChurchGroupInput): Promise<ChurchGroupItem> {
      const res = await apiRequest<{ group: ChurchGroupItem }>(`${base}/members/groups/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
      return res.group;
    },

    async getNewcomerTrack(memberId: number): Promise<NewcomerTrackItem> {
      const res = await apiRequest<{ newcomer: NewcomerTrackItem }>(`${base}/members/${memberId}/newcomer/`);
      return res.newcomer;
    },

    async updateNewcomerTrack(
      memberId: number,
      input: { stage: NewcomerStage; notes?: string; assigned_guide_id?: number | null },
    ): Promise<NewcomerTrackItem> {
      const res = await apiRequest<{ newcomer: NewcomerTrackItem }>(`${base}/members/${memberId}/newcomer/`, {
        method: "PATCH",
        body: JSON.stringify(input),
      });
      return res.newcomer;
    },

    async listAbundantLife(): Promise<AbundantLifeRecord[]> {
      const res = await apiRequest<{ records: AbundantLifeRecord[] }>(`${base}/members/abundant-life/`);
      return res.records;
    },

    async upsertAbundantLife(
      memberId: number,
      input: UpsertAbundantLifeInput,
    ): Promise<AbundantLifeRecord> {
      const res = await apiRequest<{ record: AbundantLifeRecord }>(
        `${base}/members/${memberId}/abundant-life/`,
        {
          method: "PATCH",
          body: JSON.stringify(input),
        },
      );
      return res.record;
    },

    async listOrgTree(): Promise<OrgTreeNode[]> {
      const res = await apiRequest<{ nodes: OrgTreeNode[] }>(`${base}/members/org-tree/`);
      return res.nodes;
    },

    async createOrgNode(input: CreateOrgNodeInput): Promise<OrgTreeNode> {
      const res = await apiRequest<{ node: OrgTreeNode }>(`${base}/members/org-tree/`, {
        method: "POST",
        body: JSON.stringify(input),
      });
      return res.node;
    },

    async renameOrgNode(nodeId: number, name: string): Promise<OrgTreeNode> {
      const res = await apiRequest<{ node: OrgTreeNode }>(`${base}/members/org-tree/${nodeId}/`, {
        method: "PATCH",
        body: JSON.stringify({ name }),
      });
      return res.node;
    },

    async deleteOrgNode(nodeId: number): Promise<void> {
      await apiRequest(`${base}/members/org-tree/${nodeId}/`, { method: "DELETE" });
    },

    async assignMembersToOrgNode(
      nodeId: number,
      memberIds: number[],
      mode: "add" | "remove" | "replace" = "add",
    ): Promise<OrgTreeNode> {
      const res = await apiRequest<{ node: OrgTreeNode }>(`${base}/members/org-tree/${nodeId}/members/`, {
        method: "POST",
        body: JSON.stringify({ member_ids: memberIds, mode }),
      });
      return res.node;
    },
  };
}
