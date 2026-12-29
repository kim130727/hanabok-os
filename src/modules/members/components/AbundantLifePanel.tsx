import { useMemo, useState } from "react";
import { Check, Edit3, Columns3, Plus, Search, Table2, X } from "lucide-react";
import type {
  AbundantLifeRecord,
  AbundantLifeStatus,
  UpsertAbundantLifeInput,
} from "../contracts/workspace";

export interface AbundantLifePanelProps {
  records: AbundantLifeRecord[];
  loading: boolean;
  canManage: boolean;
  onUpdate?: (memberId: number, input: UpsertAbundantLifeInput) => Promise<void>;
  onSelectMember?: (memberId: number) => void;
}

type ViewMode = "table" | "board";
type FilterMode = "all" | "follower" | "leader";

const FOLLOWER_CYCLE: AbundantLifeStatus[] = ["", "IN_PROGRESS", "DONE", "COMPLETED"];
const LEADER_CYCLE: AbundantLifeStatus[] = ["", "IN_PROGRESS", "COMPLETED"];

const PRESET_LEADER_TAGS = [
  "[이]풍삶초 수료",
  "[이]풍삶첫 수료",
  "[이]풍삶기 1회",
  "[이]풍삶기 수료",
] as const;

function statusLabel(status: AbundantLifeStatus): string {
  if (status === "COMPLETED") return "수료";
  if (status === "DONE") return "완료";
  if (status === "IN_PROGRESS") return "진행";
  return "";
}

function followerBadgeClass(status: AbundantLifeStatus): string {
  if (status === "COMPLETED") return "bg-sky-100 text-sky-900 border border-sky-200";
  if (status === "DONE") return "bg-emerald-100 text-emerald-900 border border-emerald-200";
  if (status === "IN_PROGRESS") return "bg-amber-100 text-amber-900 border border-amber-200";
  return "text-slate-300 hover:bg-slate-100 hover:text-slate-500";
}

function leaderCertBadgeClass(status: AbundantLifeStatus): string {
  if (status === "COMPLETED") return "bg-orange-100/90 text-orange-950 border border-orange-200";
  if (status === "IN_PROGRESS") return "bg-amber-100 text-amber-900 border border-amber-200";
  return "text-slate-300 hover:bg-slate-100 hover:text-slate-500";
}

function leaderTagClass(tag: string): string {
  if (tag.includes("풍삶초")) return "bg-purple-100 text-purple-900 border border-purple-200";
  if (tag.includes("풍삶첫")) return "bg-teal-100 text-teal-900 border border-teal-200";
  if (tag.includes("1회") || tag.includes("진행")) return "bg-rose-100 text-rose-900 border border-rose-200";
  return "bg-sky-100 text-sky-900 border border-sky-200";
}

function nextStatus(current: AbundantLifeStatus, cycle: AbundantLifeStatus[]): AbundantLifeStatus {
  const idx = cycle.indexOf(current);
  return cycle[(idx + 1) % cycle.length];
}

function boardStageOf(r: AbundantLifeRecord): "leader" | "foundation" | "first" | "invite" | "none" {
  if (r.leader_certified === "COMPLETED" || r.leader_statuses.length > 0) return "leader";
  if (r.follower_foundation) return "foundation";
  if (r.follower_first) return "first";
  if (r.follower_invite) return "invite";
  return "none";
}

export function AbundantLifePanel({
  records,
  loading,
  canManage,
  onUpdate,
  onSelectMember,
}: AbundantLifePanelProps) {
  const [viewMode, setViewMode] = useState<ViewMode>("table");
  const [filter, setFilter] = useState<FilterMode>("all");
  const [search, setSearch] = useState("");
  const [busyId, setBusyId] = useState<number | null>(null);

  const [editingId, setEditingId] = useState<number | null>(null);
  const [draftTags, setDraftTags] = useState<string[]>([]);
  const [customTag, setCustomTag] = useState("");
  const [draftDates, setDraftDates] = useState("");

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return records.filter((r) => {
      if (filter === "leader" && r.leader_certified !== "COMPLETED" && r.leader_statuses.length === 0) {
        return false;
      }
      if (
        filter === "follower" &&
        !r.follower_invite &&
        !r.follower_first &&
        !r.follower_foundation
      ) {
        return false;
      }
      if (q) {
        const hay = `${r.member_name} ${r.member_no} ${r.completion_dates} ${r.leader_statuses.join(" ")}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [records, filter, search]);

  const leaderCount = useMemo(
    () => records.filter((r) => r.leader_certified === "COMPLETED" || r.leader_statuses.length > 0).length,
    [records],
  );

  async function handleCycleField(
    rec: AbundantLifeRecord,
    field: "follower_invite" | "follower_first" | "follower_foundation" | "leader_certified",
  ) {
    if (!canManage || !onUpdate || busyId !== null) return;
    const cycle = field === "leader_certified" ? LEADER_CYCLE : FOLLOWER_CYCLE;
    const next = nextStatus(rec[field], cycle);
    setBusyId(rec.member_id);
    try {
      await onUpdate(rec.member_id, { [field]: next });
    } finally {
      setBusyId(null);
    }
  }

  function startEdit(rec: AbundantLifeRecord) {
    setEditingId(rec.member_id);
    setDraftTags([...rec.leader_statuses]);
    setDraftDates(rec.completion_dates);
    setCustomTag("");
  }

  function toggleTag(tag: string) {
    setDraftTags((prev) => (prev.includes(tag) ? prev.filter((t) => t !== tag) : [...prev, tag]));
  }

  function addCustomTag() {
    const trimmed = customTag.trim();
    if (!trimmed) return;
    if (!draftTags.includes(trimmed)) {
      setDraftTags((prev) => [...prev, trimmed]);
    }
    setCustomTag("");
  }

  async function saveEdit(memberId: number) {
    if (!onUpdate) return;
    setBusyId(memberId);
    try {
      await onUpdate(memberId, {
        leader_statuses: draftTags,
        completion_dates: draftDates.trim(),
      });
      setEditingId(null);
    } finally {
      setBusyId(null);
    }
  }

  const boardColumns: Array<{
    key: ReturnType<typeof boardStageOf>;
    title: string;
    items: AbundantLifeRecord[];
  }> = [
    { key: "none", title: "미이수", items: filtered.filter((r) => boardStageOf(r) === "none") },
    { key: "invite", title: "[따]풍삶초", items: filtered.filter((r) => boardStageOf(r) === "invite") },
    { key: "first", title: "[따]풍삶첫", items: filtered.filter((r) => boardStageOf(r) === "first") },
    { key: "foundation", title: "[따]풍삶기", items: filtered.filter((r) => boardStageOf(r) === "foundation") },
    { key: "leader", title: "이끄미", items: filtered.filter((r) => boardStageOf(r) === "leader") },
  ];

  return (
    <div className="space-y-3">
      {/* Top Toolbar: View Switcher (표 / 보드) + Filter + Search */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="inline-flex items-center rounded-md border border-slate-200 bg-slate-50 p-0.5 text-sm">
            <button
              type="button"
              onClick={() => setViewMode("table")}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded font-semibold transition-colors ${
                viewMode === "table"
                  ? "bg-white text-[#0D386E] shadow-xs"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <Table2 className="w-4 h-4" aria-hidden="true" />
              표
            </button>
            <button
              type="button"
              onClick={() => setViewMode("board")}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded font-semibold transition-colors ${
                viewMode === "board"
                  ? "bg-white text-[#0D386E] shadow-xs"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <Columns3 className="w-4 h-4" aria-hidden="true" />
              보드
            </button>
          </div>

          <div className="inline-flex items-center gap-1.5 text-sm">
            {(
              [
                ["all", `전체 (${records.length})`],
                ["follower", "따르미"],
                ["leader", `이끄미 (${leaderCount})`],
              ] as Array<[FilterMode, string]>
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setFilter(key)}
                className={`px-3 py-1.5 rounded-md font-semibold transition-colors ${
                  filter === key
                    ? "bg-[#1A75D2] text-white"
                    : "bg-slate-100 text-slate-600 hover:bg-slate-200"
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        <div className="relative">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" aria-hidden="true" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="이름 · 수료년일 검색"
            className="w-52 sm:w-64 pl-9 pr-3 py-2 rounded-md border border-slate-300 bg-white text-sm"
          />
        </div>
      </div>

      {/* Table View (Notion-style) */}
      {viewMode === "table" ? (
        <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
          <table className="w-full text-[15px] border-collapse">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-left text-[13px] text-slate-600 font-semibold">
                <th className="py-3 pl-4 pr-3 whitespace-nowrap">이름</th>
                <th className="py-3 px-3 text-center whitespace-nowrap">[따]풍삶초</th>
                <th className="py-3 px-3 text-center whitespace-nowrap">[따]풍삶첫</th>
                <th className="py-3 px-3 text-center whitespace-nowrap">[따]풍삶기</th>
                <th className="py-3 px-3 text-center whitespace-nowrap">이끄미수료</th>
                <th className="py-3 px-3 whitespace-nowrap">[이]현황</th>
                <th className="py-3 px-3 whitespace-nowrap">수료년일</th>
                {canManage && onUpdate && <th className="py-3 pl-2 pr-4 w-14 text-center">편집</th>}
              </tr>
            </thead>
            <tbody>
              {loading ? (
                <tr>
                  <td colSpan={8} className="py-10 text-center text-slate-400">
                    불러오는 중...
                  </td>
                </tr>
              ) : filtered.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-10 text-center text-slate-400">
                    표시할 교육 현황이 없습니다.
                  </td>
                </tr>
              ) : (
                filtered.map((rec) => {
                  const isEditing = editingId === rec.member_id;
                  const isBusy = busyId === rec.member_id;
                  return (
                    <tr
                      key={rec.member_id}
                      className="border-b border-slate-100 last:border-b-0 hover:bg-slate-50/70 align-middle"
                    >
                      <td className="py-2 pl-3 pr-2 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => onSelectMember?.(rec.member_id)}
                          className="font-semibold text-slate-900 hover:text-[#1A75D2] hover:underline"
                        >
                          {rec.member_name}
                        </button>
                      </td>

                      {(["follower_invite", "follower_first", "follower_foundation"] as const).map((field) => (
                        <td key={field} className="py-3 px-3 text-center whitespace-nowrap">
                          <button
                            type="button"
                            disabled={!canManage || !onUpdate || isBusy}
                            onClick={() => void handleCycleField(rec, field)}
                            title={canManage ? "클릭하여 상태 변경 (진행/완료/수료)" : undefined}
                            className={`inline-flex items-center justify-center min-w-[52px] px-2.5 py-1 rounded text-xs font-semibold transition-colors ${followerBadgeClass(
                              rec[field],
                            )}`}
                          >
                            {statusLabel(rec[field]) || "—"}
                          </button>
                        </td>
                      ))}

                      <td className="py-3 px-3 text-center whitespace-nowrap">
                        <button
                          type="button"
                          disabled={!canManage || !onUpdate || isBusy}
                          onClick={() => void handleCycleField(rec, "leader_certified")}
                          title={canManage ? "클릭하여 이끄미 수료 상태 변경" : undefined}
                          className={`inline-flex items-center justify-center min-w-[52px] px-2.5 py-1 rounded text-xs font-semibold transition-colors ${leaderCertBadgeClass(
                            rec.leader_certified,
                          )}`}
                        >
                          {statusLabel(rec.leader_certified) || "—"}
                        </button>
                      </td>

                      <td className="py-2 px-2">
                        {isEditing ? (
                          <div className="space-y-1.5 min-w-[220px]">
                            <div className="flex flex-wrap gap-1">
                              {PRESET_LEADER_TAGS.map((tag) => {
                                const active = draftTags.includes(tag);
                                return (
                                  <button
                                    key={tag}
                                    type="button"
                                    onClick={() => toggleTag(tag)}
                                    className={`px-2 py-0.5 rounded text-[11px] font-semibold transition-colors ${
                                      active
                                        ? leaderTagClass(tag)
                                        : "bg-slate-100 text-slate-400 border border-slate-200 hover:text-slate-600"
                                    }`}
                                  >
                                    {tag}
                                  </button>
                                );
                              })}
                              {draftTags
                                .filter((t) => !(PRESET_LEADER_TAGS as readonly string[]).includes(t))
                                .map((tag) => (
                                  <button
                                    key={tag}
                                    type="button"
                                    onClick={() => toggleTag(tag)}
                                    className={`inline-flex items-center gap-0.5 px-2 py-0.5 rounded text-[11px] font-semibold ${leaderTagClass(tag)}`}
                                  >
                                    {tag}
                                    <X className="w-2.5 h-2.5" aria-hidden="true" />
                                  </button>
                                ))}
                            </div>
                            <div className="flex gap-1">
                              <input
                                value={customTag}
                                onChange={(e) => setCustomTag(e.target.value)}
                                onKeyDown={(e) => {
                                  if (e.key === "Enter") {
                                    e.preventDefault();
                                    addCustomTag();
                                  }
                                }}
                                placeholder="태그 직접 추가"
                                className="flex-1 px-2 py-0.5 rounded border border-slate-300 text-[11px]"
                              />
                              <button
                                type="button"
                                onClick={addCustomTag}
                                className="px-1.5 py-0.5 rounded bg-slate-200 text-slate-700 hover:bg-slate-300"
                                aria-label="태그 추가"
                              >
                                <Plus className="w-3 h-3" aria-hidden="true" />
                              </button>
                            </div>
                          </div>
                        ) : (
                          <div className="flex flex-wrap gap-1">
                            {rec.leader_statuses.map((tag) => (
                              <span
                                key={tag}
                                className={`inline-flex items-center px-2 py-0.5 rounded text-[11px] font-semibold whitespace-nowrap ${leaderTagClass(
                                  tag,
                                )}`}
                              >
                                {tag}
                              </span>
                            ))}
                          </div>
                        )}
                      </td>

                      <td className="py-2 px-2">
                        {isEditing ? (
                          <input
                            value={draftDates}
                            onChange={(e) => setDraftDates(e.target.value)}
                            placeholder="[따]초('25 3/10), 첫/기('25 11/16)"
                            className="w-full min-w-[180px] px-2 py-1 rounded border border-slate-300 text-xs"
                          />
                        ) : (
                          <span className="text-slate-600">{rec.completion_dates || ""}</span>
                        )}
                      </td>

                      {canManage && onUpdate && (
                        <td className="py-2 pl-2 pr-3 text-center whitespace-nowrap">
                          {isEditing ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                disabled={isBusy}
                                onClick={() => void saveEdit(rec.member_id)}
                                aria-label="저장"
                                className="p-1 rounded bg-[#1A75D2] text-white hover:bg-[#145CA8]"
                              >
                                <Check className="w-3.5 h-3.5" aria-hidden="true" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingId(null)}
                                aria-label="취소"
                                className="p-1 rounded border border-slate-300 text-slate-600 hover:bg-slate-100"
                              >
                                <X className="w-3.5 h-3.5" aria-hidden="true" />
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() => startEdit(rec)}
                              aria-label={`${rec.member_name} 교육 현황 편집`}
                              className="p-1 rounded text-slate-500 hover:bg-slate-100 hover:text-[#1A75D2]"
                            >
                              <Edit3 className="w-3.5 h-3.5" aria-hidden="true" />
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      ) : (
        /* Board View (Notion-style Kanban) */
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
          {boardColumns.map((col) => (
            <div
              key={col.key}
              className="rounded-lg bg-slate-50 border border-slate-200 p-2.5 flex flex-col gap-2 min-h-[260px]"
            >
              <div className="flex items-center justify-between px-1 pb-1 border-b border-slate-200 text-xs font-bold text-[#0D386E]">
                <span>{col.title}</span>
                <span className="px-1.5 py-0.5 rounded-full bg-slate-200 text-slate-700 text-[10px] tabular-nums">
                  {col.items.length}
                </span>
              </div>
              {col.items.length === 0 ? (
                <div className="py-6 text-center text-[11px] text-slate-400">없음</div>
              ) : (
                col.items.map((rec) => (
                  <button
                    key={rec.member_id}
                    type="button"
                    onClick={() => onSelectMember?.(rec.member_id)}
                    className="text-left p-2.5 rounded-md bg-white border border-slate-200 hover:border-[#1A75D2] shadow-xs space-y-1.5 transition-colors"
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="font-semibold text-xs text-slate-900">{rec.member_name}</span>
                      {rec.leader_certified && (
                        <span className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${leaderCertBadgeClass(rec.leader_certified)}`}>
                          이끄미 {statusLabel(rec.leader_certified)}
                        </span>
                      )}
                    </div>
                    {rec.leader_statuses.length > 0 && (
                      <div className="flex flex-wrap gap-1">
                        {rec.leader_statuses.map((tag) => (
                          <span key={tag} className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${leaderTagClass(tag)}`}>
                            {tag}
                          </span>
                        ))}
                      </div>
                    )}
                    {rec.completion_dates && (
                      <div className="text-[11px] text-slate-500 truncate">{rec.completion_dates}</div>
                    )}
                  </button>
                ))
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
