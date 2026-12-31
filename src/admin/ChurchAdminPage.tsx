import { useCallback, useEffect, useMemo, useState, type FormEvent } from "react";
import { AlertTriangle, CheckCircle2, ClipboardList, Copy, KeyRound, Plus, Search, ShieldCheck, Trash2, Users } from "lucide-react";
import { PortalHeader } from "../shell/Portal";
import { useTenant } from "../tenant/TenantContext";
import type { ChurchRoleAssignment } from "../tenant/types";
import {
  adminApi,
  type AdminApprovalPolicy,
  type AdminUserAccess,
  type ChurchAdminOverview,
} from "./api";

const PERMISSION_LABELS: Record<string, string> = {
  "admin.manage": "교회 관리자 설정·권한·결재선 관리",
  "members.read": "교적 조회",
  "members.write": "교적 등록·수정",
  "members.export": "교적 내보내기 (민감)",
  "office.read": "Office 문서 조회",
  "office.write": "Office 문서 작성·수정",
  "office.share": "Office 문서 공유",
  "erp.budget.read": "ERP 예산 조회",
  "erp.budget.write": "ERP 예산 관리",
  "erp.expense.create": "ERP 지출 신청",
  "erp.approval.decide": "전자결재 승인·반려",
  "erp.payment.confirm": "ERP 실제 지급 확정 (민감)",
};

const APP_CAPABILITY_GROUPS = [
  {
    id: "app-office",
    label: "Office (문서 관리)",
    keys: ["office.read", "office.write", "office.share"],
  },
  {
    id: "app-approvals",
    label: "전자결재 (상신·조회)",
    keys: ["erp.expense.create"],
  },
  {
    id: "app-erp",
    label: "ERP (예산·지출·회계)",
    keys: ["erp.budget.read", "erp.budget.write"],
  },
  {
    id: "app-members",
    label: "Members (교적·출석)",
    keys: ["members.read", "members.write"],
  },
] as const;

const RESPONSIBILITY_CAPABILITIES = [
  { key: "erp.approval.decide", label: "결재 승인 (결재선 결재자 임명 가능)" },
  { key: "erp.payment.confirm", label: "재정 지급 확정 (민감 · 셀프 부여 불가)" },
  { key: "members.export", label: "교적 내보내기 (민감 · 셀프 부여 불가)" },
  { key: "admin.manage", label: "교회 관리자 (권한·역할·결재선 관리)" },
] as const;

export function ChurchAdminPage() {
  const { activeTenant, getIdToken, user } = useTenant();
  const churchId = activeTenant?.id ?? "";

  const [tab, setTab] = useState<"users" | "roles" | "policies" | "audit">("users");
  const [overview, setOverview] = useState<ChurchAdminOverview | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");

  // 교인 검색
  const [memberQuery, setMemberQuery] = useState("");
  const [memberResults, setMemberResults] = useState<
    Array<{
      id: string;
      memberNo: string;
      name: string;
      email: string;
      phone: string;
      position: string;
      linkedUid: string | null;
      hasHomonym: boolean;
    }>
  >([]);

  // 초대 생성
  const [inviteEmail, setInviteEmail] = useState("");
  const [inviteName, setInviteName] = useState("");
  const [inviteMemberId, setInviteMemberId] = useState("");
  const [inviteRoleId, setInviteRoleId] = useState("member");
  const [inviteDeptId, setInviteDeptId] = useState("");
  const [createdInviteUrl, setCreatedInviteUrl] = useState("");

  // 사용자 권한 편집
  const [selectedUser, setSelectedUser] = useState<AdminUserAccess | null>(null);
  const [editActive, setEditActive] = useState(true);
  const [editMemberId, setEditMemberId] = useState("");
  const [editAssignments, setEditAssignments] = useState<ChurchRoleAssignment[]>([]);
  const [editReason, setEditReason] = useState("");
  const [newRoleId, setNewRoleId] = useState("member");
  const [newDeptId, setNewDeptId] = useState("");
  const [impactedWarning, setImpactedWarning] = useState<Array<{ id: string; title: string }>>([]);

  // 역할(권한 묶음) 편집
  const [roleIdInput, setRoleIdInput] = useState("committee_member");
  const [roleNameInput, setRoleNameInput] = useState("");
  const [roleDescInput, setRoleDescInput] = useState("");
  const [rolePermsInput, setRolePermsInput] = useState<string[]>([
    "office.read",
    "office.write",
    "erp.expense.create",
  ]);

  // 결재선 정책 편집
  const [policyId, setPolicyId] = useState("pol-expense-edu-1");
  const [policyName, setPolicyName] = useState("");
  const [policyDocType, setPolicyDocType] = useState<"EXPENSE" | "OFFICIAL" | "GENERAL">("EXPENSE");
  const [policyDeptId, setPolicyDeptId] = useState("education");
  const [policyMinAmount, setPolicyMinAmount] = useState("0");
  const [policyMaxAmount, setPolicyMaxAmount] = useState("500000");
  const [policyApproverUids, setPolicyApproverUids] = useState("");

  // 경계 금액 미리보기 시뮬레이터
  const [simDocType, setSimDocType] = useState<"EXPENSE" | "OFFICIAL" | "GENERAL">("EXPENSE");
  const [simDeptId, setSimDeptId] = useState("education");
  const [simAmount, setSimAmount] = useState("500000");

  const loadOverview = useCallback(async () => {
    if (!churchId) return;
    setLoading(true);
    setError("");
    try {
      const data = await adminApi.getChurchOverview(getIdToken, churchId);
      setOverview(data);
    } catch (err) {
      setError(err instanceof Error ? err.message : "교회 관리 정보를 불러오지 못했습니다.");
    } finally {
      setLoading(false);
    }
  }, [churchId, getIdToken]);

  useEffect(() => {
    void loadOverview();
  }, [loadOverview]);

  function openUserEditor(u: AdminUserAccess) {
    setSelectedUser(u);
    setEditActive(u.active);
    setEditMemberId(u.memberId ?? "");
    setEditAssignments(u.roleAssignments ?? []);
    setEditReason("");
    setImpactedWarning([]);
  }

  // 저장 전 실제로 가능한 업무와 대상 부서 미리보기
  const permissionPreview = useMemo(() => {
    if (!overview) return [];
    const rolesById = new Map(overview.roles.map((r) => [r.id, r]));
    const deptsById = new Map(overview.departments.map((d) => [d.id, d.name]));
    const byPerm = new Map<string, Set<string>>();
    for (const a of editAssignments) {
      const def = rolesById.get(a.roleId);
      if (!def) continue;
      for (const p of def.permissions) {
        if (!byPerm.has(p)) byPerm.set(p, new Set());
        byPerm.get(p)!.add(a.departmentId ? (deptsById.get(a.departmentId) ?? a.departmentId) : "교회 전체");
      }
    }
    return Array.from(byPerm.entries()).map(([perm, set]) => ({
      perm,
      label: PERMISSION_LABELS[perm] ?? perm,
      scopes: set.has("교회 전체") ? ["교회 전체"] : Array.from(set),
    }));
  }, [overview, editAssignments]);

  // 결재 승인(erp.approval.decide) 권한을 가진 후보자 목록
  const approverCandidates = useMemo(() => {
    if (!overview) return [];
    const rolesById = new Map(overview.roles.map((r) => [r.id, r]));
    return overview.users.filter((u) => {
      if (!u.active) return false;
      const assignments = u.roleAssignments ?? [];
      return assignments.some((a) => {
        const def = rolesById.get(a.roleId);
        if (!def?.permissions.includes("erp.approval.decide")) return false;
        return a.departmentId === null || a.departmentId === policyDeptId;
      });
    });
  }, [overview, policyDeptId]);

  // 경계 금액 매칭 결과 미리보기
  const simulatedPolicy: AdminApprovalPolicy | null = useMemo(() => {
    if (!overview) return null;
    const amt = Number(simAmount);
    if (!Number.isFinite(amt)) return null;
    return (
      overview.approvalPolicies.find((p) => {
        if (p.docType !== simDocType || p.departmentId !== simDeptId) return false;
        const max = p.maxAmount === null ? Number.POSITIVE_INFINITY : p.maxAmount;
        return amt >= p.minAmount && amt <= max;
      }) ?? null
    );
  }, [overview, simDocType, simDeptId, simAmount]);

  async function handleMemberSearch(e: FormEvent) {
    e.preventDefault();
    setError("");
    try {
      const res = await adminApi.searchMembers(getIdToken, churchId, memberQuery);
      setMemberResults(res.members);
    } catch (err) {
      setError(err instanceof Error ? err.message : "교인 검색에 실패했습니다.");
    }
  }

  async function handleCreateInvite(e: FormEvent) {
    e.preventDefault();
    setError("");
    setNotice("");
    setCreatedInviteUrl("");
    try {
      const res = await adminApi.createInvitation(getIdToken, churchId, {
        targetEmail: inviteEmail.trim(),
        targetName: inviteName.trim() || undefined,
        memberId: inviteMemberId.trim() || null,
        roleAssignments: [{ roleId: inviteRoleId, departmentId: inviteDeptId || null }],
      });
      const url = `${window.location.origin}/c/${churchId}/login?invite=${res.invitation.id}`;
      setCreatedInviteUrl(url);
      setInviteEmail("");
      setInviteName("");
      setInviteMemberId("");
      setNotice("만료되는 초대 링크가 생성되었습니다.");
      await loadOverview();
    } catch (err) {
      setError(err instanceof Error ? err.message : "초대 생성에 실패했습니다.");
    }
  }

  async function handleSaveAccess(e: FormEvent) {
    e.preventDefault();
    if (!selectedUser) return;
    setError("");
    setNotice("");
    try {
      const res = await adminApi.updateChurchAccess(getIdToken, churchId, selectedUser.uid, {
        active: editActive,
        memberId: editMemberId.trim() || null,
        displayName: selectedUser.displayName,
        email: selectedUser.email,
        roleAssignments: editAssignments,
        reason: editReason.trim(),
      });
      setImpactedWarning(res.impactedApprovals);
      setNotice(`${selectedUser.displayName ?? selectedUser.uid} 권한이 저장되었고 감사 이력에 기록되었습니다.`);
      await loadOverview();
    } catch (err) {
      setError(err instanceof Error ? err.message : "권한 저장에 실패했습니다.");
    }
  }

  async function handleSaveRole(e: FormEvent) {
    e.preventDefault();
    setError("");
    setNotice("");
    try {
      await adminApi.upsertChurchRole(getIdToken, churchId, roleIdInput.trim(), {
        name: roleNameInput.trim(),
        description: roleDescInput.trim(),
        permissions: rolePermsInput,
        reason: `역할(${roleNameInput.trim()}) 권한 묶음 저장`,
      });
      setNotice(`역할 '${roleNameInput.trim()}'이(가) 저장되었습니다.`);
      await loadOverview();
    } catch (err) {
      setError(err instanceof Error ? err.message : "역할 저장에 실패했습니다.");
    }
  }

  async function handleDeleteRole(id: string) {
    setError("");
    setNotice("");
    try {
      await adminApi.deleteChurchRole(getIdToken, churchId, id);
      setNotice(`역할(${id})이 삭제되었습니다.`);
      await loadOverview();
    } catch (err) {
      setError(err instanceof Error ? err.message : "역할 삭제에 실패했습니다.");
    }
  }

  function togglePermGroup(keys: readonly string[]) {
    const allSelected = keys.every((k) => rolePermsInput.includes(k));
    if (allSelected) {
      setRolePermsInput((prev) => prev.filter((k) => !keys.includes(k)));
    } else {
      setRolePermsInput((prev) => Array.from(new Set([...prev, ...keys])));
    }
  }

  async function handleSavePolicy(e: FormEvent) {
    e.preventDefault();
    setError("");
    setNotice("");
    try {
      const approverUids = policyApproverUids
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean);
      await adminApi.upsertApprovalPolicy(getIdToken, churchId, policyId.trim(), {
        name: policyName.trim() || `${policyDeptId} ${policyDocType} 결재선`,
        docType: policyDocType,
        departmentId: policyDeptId,
        minAmount: Number(policyMinAmount),
        maxAmount: policyMaxAmount.trim() === "" ? null : Number(policyMaxAmount),
        approverUids,
        reason: "교회 관리자 결재선 정책 저장",
      });
      setNotice("결재선 정책이 저장되었습니다. 신규 상신 문서부터 적용됩니다.");
      await loadOverview();
    } catch (err) {
      setError(err instanceof Error ? err.message : "결재선 저장에 실패했습니다.");
    }
  }

  if (!activeTenant) return null;

  return (
    <div className="min-h-screen bg-slate-50">
      <PortalHeader />
      <main className="mx-auto max-w-6xl px-4 py-8">
        <div className="mb-6 flex flex-wrap items-center justify-between gap-4">
          <div>
            <p className="text-xs font-semibold uppercase tracking-wide text-teal-700">
              /c/{churchId}/admin · 교회 관리자센터
            </p>
            <h1 className="text-2xl font-bold text-slate-900">{activeTenant.name} 권한 · 결재선 관리</h1>
          </div>
          <div className="flex flex-wrap gap-2">
            {(
              [
                ["users", "사용자 · 교인연결", Users],
                ["roles", "역할(권한 묶음)", KeyRound],
                ["policies", "결재선 정책", ClipboardList],
                ["audit", "변경 이력", ShieldCheck],
              ] as const
            ).map(([key, label, Icon]) => (
              <button
                key={key}
                type="button"
                onClick={() => setTab(key)}
                className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-semibold ${
                  tab === key
                    ? "bg-slate-900 text-white"
                    : "bg-white text-slate-700 ring-1 ring-slate-200 hover:bg-slate-50"
                }`}
              >
                <Icon className="h-3.5 w-3.5" />
                {label}
              </button>
            ))}
          </div>
        </div>

        {error && <div className="mb-4 rounded-xl bg-rose-50 px-4 py-3 text-sm text-rose-700">{error}</div>}
        {notice && <div className="mb-4 rounded-xl bg-emerald-50 px-4 py-3 text-sm text-emerald-800">{notice}</div>}
        {loading && !overview && <p className="text-sm text-slate-500">불러오는 중…</p>}

        {overview && tab === "users" && (
          <div className="grid gap-6 lg:grid-cols-3">
            {/* 왼쪽: 소속 사용자 목록 & 초대 */}
            <div className="space-y-6">
              <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
                <h2 className="mb-3 text-sm font-bold text-slate-900">소속 계정 ({overview.users.length})</h2>
                <div className="divide-y divide-slate-100">
                  {overview.users.map((u) => (
                    <button
                      key={u.uid}
                      type="button"
                      onClick={() => openUserEditor(u)}
                      className={`flex w-full items-center justify-between py-2.5 text-left text-xs hover:bg-slate-50 ${
                        selectedUser?.uid === u.uid ? "rounded-lg bg-teal-50/70 px-2" : ""
                      }`}
                    >
                      <div>
                        <p className="font-semibold text-slate-900">
                          {u.displayName || u.uid}
                          {u.uid === user?.uid && <span className="ml-1 text-[10px] text-teal-700">(나)</span>}
                        </p>
                        <p className="text-[11px] text-slate-500">
                          {u.email || u.uid} {u.memberId ? `· 교인#${u.memberId}` : "· 교인 미연결"}
                        </p>
                      </div>
                      <span
                        className={`rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                          u.active ? "bg-emerald-50 text-emerald-700" : "bg-slate-100 text-slate-500"
                        }`}
                      >
                        {u.active ? "활성" : "중지"}
                      </span>
                    </button>
                  ))}
                </div>
              </section>

              <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
                <h2 className="mb-3 text-sm font-bold text-slate-900">미가입자 초대 링크 발급</h2>
                <form onSubmit={handleCreateInvite} className="space-y-2.5 text-xs">
                  <input
                    type="email"
                    required
                    value={inviteEmail}
                    onChange={(e) => setInviteEmail(e.target.value)}
                    placeholder="초대할 이메일"
                    className="w-full rounded-lg border border-slate-300 px-3 py-2"
                  />
                  <input
                    value={inviteName}
                    onChange={(e) => setInviteName(e.target.value)}
                    placeholder="이름"
                    className="w-full rounded-lg border border-slate-300 px-3 py-2"
                  />
                  <input
                    value={inviteMemberId}
                    onChange={(e) => setInviteMemberId(e.target.value)}
                    placeholder="연결할 교인 ID (선택)"
                    className="w-full rounded-lg border border-slate-300 px-3 py-2"
                  />
                  <div className="grid grid-cols-2 gap-2">
                    <select
                      value={inviteRoleId}
                      onChange={(e) => setInviteRoleId(e.target.value)}
                      className="rounded-lg border border-slate-300 px-2 py-2"
                    >
                      {overview.roles.map((r) => (
                        <option key={r.id} value={r.id}>{r.name}</option>
                      ))}
                    </select>
                    <select
                      value={inviteDeptId}
                      onChange={(e) => setInviteDeptId(e.target.value)}
                      className="rounded-lg border border-slate-300 px-2 py-2"
                    >
                      <option value="">교회 전체</option>
                      {overview.departments.map((d) => (
                        <option key={d.id} value={d.id}>{d.name}</option>
                      ))}
                    </select>
                  </div>
                  <button type="submit" className="portal-primary w-full py-2 text-xs">
                    7일 만료 초대 생성
                  </button>
                </form>
                {createdInviteUrl && (
                  <div className="mt-3 rounded-lg bg-teal-50 p-2.5 text-[11px] text-teal-900">
                    <code className="block break-all">{createdInviteUrl}</code>
                    <button
                      type="button"
                      onClick={() => void navigator.clipboard.writeText(createdInviteUrl)}
                      className="mt-1.5 inline-flex items-center gap-1 font-semibold text-teal-700"
                    >
                      <Copy className="h-3 w-3" /> 복사
                    </button>
                  </div>
                )}
              </section>
            </div>

            {/* 오른쪽: 교인 검색 + 권한 편집기 */}
            <div className="space-y-6 lg:col-span-2">
              <section className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
                <h2 className="mb-3 text-sm font-bold text-slate-900">현재 교회 교인 검색 (이름 · 이메일 · 교인번호)</h2>
                <form onSubmit={handleMemberSearch} className="flex gap-2">
                  <input
                    value={memberQuery}
                    onChange={(e) => setMemberQuery(e.target.value)}
                    placeholder="동명이인은 자동 연결하지 않고 후보 전체를 표시합니다"
                    className="flex-1 rounded-lg border border-slate-300 px-3 py-2 text-xs"
                  />
                  <button type="submit" className="inline-flex items-center gap-1 rounded-lg bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white">
                    <Search className="h-3.5 w-3.5" /> 검색
                  </button>
                </form>
                {memberResults.length > 0 && (
                  <div className="mt-3 divide-y divide-slate-100 text-xs">
                    {memberResults.map((m) => (
                      <div key={m.id} className="flex items-center justify-between py-2">
                        <div>
                          <span className="font-semibold text-slate-900">{m.name}</span>
                          <span className="ml-2 text-slate-500">#{m.memberNo} · {m.email || m.phone || "연락처 없음"}</span>
                          {m.hasHomonym && (
                            <span className="ml-2 rounded bg-amber-100 px-1.5 py-0.5 text-[10px] font-semibold text-amber-800">
                              동명이인 주의
                            </span>
                          )}
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            if (selectedUser) setEditMemberId(m.id);
                            else setInviteMemberId(m.id);
                          }}
                          className="rounded-md bg-teal-50 px-2.5 py-1 text-[11px] font-semibold text-teal-700 hover:bg-teal-100"
                        >
                          선택 연결
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </section>

              {selectedUser ? (
                <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
                  <h2 className="text-base font-bold text-slate-900">
                    권한 및 부서 범위 설정 · {selectedUser.displayName ?? selectedUser.uid}
                  </h2>
                  <p className="mt-1 text-xs text-slate-500">
                    역할과 부서를 쌍으로 지정합니다. 교육부 회계와 선교부 결재자를 겸임해도 권한이 서로 섞이지 않습니다.
                  </p>

                  {impactedWarning.length > 0 && (
                    <div className="mt-3 rounded-xl border border-amber-200 bg-amber-50 p-3 text-xs text-amber-900">
                      <p className="flex items-center gap-1 font-bold">
                        <AlertTriangle className="h-4 w-4" /> 진행 중인 결재 문서 {impactedWarning.length}건에 이 사용자가 포함되어 있습니다
                      </p>
                      <ul className="mt-1 list-disc pl-4">
                        {impactedWarning.map((a) => (
                          <li key={a.id}>{a.title} ({a.id}) — 필요 시 별도 결재자 재지정을 진행하세요.</li>
                        ))}
                      </ul>
                    </div>
                  )}

                  <form onSubmit={handleSaveAccess} className="mt-4 space-y-4 text-xs">
                    <div className="grid gap-3 sm:grid-cols-2">
                      <label className="flex items-center gap-2 font-medium text-slate-700">
                        <input
                          type="checkbox"
                          checked={editActive}
                          onChange={(e) => setEditActive(e.target.checked)}
                        />
                        이 교회 소속 활성 (해제 시 이 교회만 중지됨)
                      </label>
                      <label className="block font-medium text-slate-700">
                        연결된 교인 ID
                        <input
                          value={editMemberId}
                          onChange={(e) => setEditMemberId(e.target.value)}
                          placeholder="교인 검색에서 선택 또는 입력"
                          className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-1.5"
                        />
                      </label>
                    </div>

                    <div>
                      <p className="mb-2 font-semibold text-slate-700">역할 × 부서 배정</p>
                      <div className="mb-2 flex flex-wrap gap-2">
                        {editAssignments.map((a, idx) => (
                          <span
                            key={`${a.roleId}-${a.departmentId ?? "all"}-${idx}`}
                            className="inline-flex items-center gap-1.5 rounded-lg bg-slate-100 px-2.5 py-1 text-xs font-medium text-slate-800"
                          >
                            {overview.roles.find((r) => r.id === a.roleId)?.name ?? a.roleId}
                            <span className="text-slate-400">@</span>
                            {a.departmentId
                              ? (overview.departments.find((d) => d.id === a.departmentId)?.name ?? a.departmentId)
                              : "교회 전체"}
                            <button
                              type="button"
                              onClick={() => setEditAssignments((prev) => prev.filter((_, i) => i !== idx))}
                              className="text-slate-400 hover:text-rose-600"
                            >
                              <Trash2 className="h-3 w-3" />
                            </button>
                          </span>
                        ))}
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <select
                          value={newRoleId}
                          onChange={(e) => setNewRoleId(e.target.value)}
                          className="rounded-lg border border-slate-300 px-2.5 py-1.5"
                        >
                          {overview.roles.map((r) => (
                            <option key={r.id} value={r.id}>{r.name}</option>
                          ))}
                        </select>
                        <select
                          value={newDeptId}
                          onChange={(e) => setNewDeptId(e.target.value)}
                          className="rounded-lg border border-slate-300 px-2.5 py-1.5"
                        >
                          <option value="">교회 전체</option>
                          {overview.departments.map((d) => (
                            <option key={d.id} value={d.id}>{d.name}</option>
                          ))}
                        </select>
                        <button
                          type="button"
                          onClick={() =>
                            setEditAssignments((prev) => [
                              ...prev,
                              { roleId: newRoleId, departmentId: newDeptId || null },
                            ])
                          }
                          className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-50"
                        >
                          <Plus className="h-3.5 w-3.5" /> 추가
                        </button>
                      </div>
                    </div>

                    {/* 저장 전 실제 가능 업무 미리보기 */}
                    <div className="rounded-xl bg-slate-50 p-3">
                      <p className="mb-1.5 font-bold text-slate-800">저장 전 실제 가능 업무 · 대상 부서 미리보기</p>
                      {permissionPreview.length === 0 ? (
                        <p className="text-slate-500">부여된 업무 권한이 없습니다.</p>
                      ) : (
                        <ul className="space-y-1">
                          {permissionPreview.map((item) => (
                            <li key={item.perm} className="flex items-center justify-between gap-2">
                              <span className="text-slate-700">{item.label}</span>
                              <span className="rounded bg-white px-2 py-0.5 text-[11px] font-semibold text-teal-700 ring-1 ring-slate-200">
                                {item.scopes.join(", ")}
                              </span>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>

                    <label className="block font-medium text-slate-700">
                      변경 사유 (감사 이력 기록 필수) *
                      <input
                        required
                        value={editReason}
                        onChange={(e) => setEditReason(e.target.value)}
                        placeholder="예: 2027년 교육부 회계 담당자 임명"
                        className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                      />
                    </label>

                    <button type="submit" className="portal-primary px-5 py-2.5 text-xs">
                      권한 저장 및 감사 이력 기록
                    </button>
                  </form>
                </section>
              ) : (
                <div className="rounded-2xl border border-dashed border-slate-300 bg-white p-8 text-center text-xs text-slate-500">
                  왼쪽 목록에서 계정을 선택하면 부서별 역할·교인 연결을 편집할 수 있습니다.
                </div>
              )}
            </div>
          </div>
        )}

        {overview && tab === "roles" && (
          <div className="grid gap-6 lg:grid-cols-2">
            <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
              <h2 className="text-base font-bold text-slate-900">우리 교회 역할(권한 묶음) 만들기 · 수정</h2>
              <p className="mt-1 text-xs text-slate-500">
                장로·집사·운영위원·위원장 등 교회 용어대로 이름을 짓고, 허용할 앱과 책임 권한만 체크하세요.
              </p>
              <form onSubmit={handleSaveRole} className="mt-4 space-y-4 text-xs">
                <div className="grid grid-cols-2 gap-2">
                  <label className="block font-medium">
                    역할 코드 (영문) *
                    <input
                      required
                      value={roleIdInput}
                      onChange={(e) => setRoleIdInput(e.target.value)}
                      placeholder="예: committee_member, chair"
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                  <label className="block font-medium">
                    교회 표시 이름 *
                    <input
                      required
                      value={roleNameInput}
                      onChange={(e) => setRoleNameInput(e.target.value)}
                      placeholder="예: 운영위원, 위원장, 장로"
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                </div>
                <label className="block font-medium">
                  설명 (선택)
                  <input
                    value={roleDescInput}
                    onChange={(e) => setRoleDescInput(e.target.value)}
                    placeholder="예: Office·전자결재·Members 사용 및 부서 결재자"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                  />
                </label>

                <div className="rounded-xl bg-slate-50 p-3.5">
                  <p className="mb-2 font-bold text-slate-800">① 앱 사용 권한</p>
                  <div className="grid gap-2 sm:grid-cols-2">
                    {APP_CAPABILITY_GROUPS.map((g) => {
                      const checked = g.keys.every((k) => rolePermsInput.includes(k));
                      return (
                        <label
                          key={g.id}
                          className="flex cursor-pointer items-center gap-2 rounded-lg bg-white px-3 py-2 ring-1 ring-slate-200"
                        >
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => togglePermGroup(g.keys)}
                          />
                          <span className="font-medium text-slate-800">{g.label}</span>
                        </label>
                      );
                    })}
                  </div>
                </div>

                <div className="rounded-xl bg-slate-50 p-3.5">
                  <p className="mb-2 font-bold text-slate-800">② 책임 권한</p>
                  <div className="space-y-2">
                    {RESPONSIBILITY_CAPABILITIES.map((r) => (
                      <label
                        key={r.key}
                        className="flex cursor-pointer items-center gap-2 rounded-lg bg-white px-3 py-2 ring-1 ring-slate-200"
                      >
                        <input
                          type="checkbox"
                          checked={rolePermsInput.includes(r.key)}
                          onChange={() => togglePermGroup([r.key])}
                        />
                        <span className="font-medium text-slate-800">{r.label}</span>
                      </label>
                    ))}
                  </div>
                </div>

                <button type="submit" className="portal-primary w-full py-2.5 text-xs">
                  역할 저장
                </button>
              </form>
            </section>

            <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
              <h2 className="mb-3 text-base font-bold text-slate-900">
                등록된 역할 목록 ({overview.roles.length})
              </h2>
              <div className="divide-y divide-slate-100 text-xs">
                {overview.roles.map((r) => (
                  <div key={r.id} className="flex items-start justify-between gap-3 py-3">
                    <div>
                      <p className="font-bold text-slate-900">
                        {r.name} <code className="ml-1 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-500">{r.id}</code>
                      </p>
                      {r.description && <p className="mt-0.5 text-slate-500">{r.description}</p>}
                      <div className="mt-1.5 flex flex-wrap gap-1">
                        {r.permissions.map((p) => (
                          <span key={p} className="rounded bg-teal-50 px-1.5 py-0.5 text-[10px] font-medium text-teal-800">
                            {PERMISSION_LABELS[p] ?? p}
                          </span>
                        ))}
                      </div>
                    </div>
                    <div className="flex shrink-0 gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          setRoleIdInput(r.id);
                          setRoleNameInput(r.name);
                          setRoleDescInput(r.description);
                          setRolePermsInput([...r.permissions]);
                        }}
                        className="rounded-lg border border-slate-200 px-2.5 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-50"
                      >
                        편집
                      </button>
                      {r.id !== "church_admin" && r.id !== "member" && (
                        <button
                          type="button"
                          onClick={() => void handleDeleteRole(r.id)}
                          className="rounded-lg border border-rose-200 px-2 py-1 text-[11px] font-semibold text-rose-600 hover:bg-rose-50"
                        >
                          삭제
                        </button>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </section>
          </div>
        )}

        {overview && tab === "policies" && (
          <div className="grid gap-6 lg:grid-cols-2">
            <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
              <h2 className="text-base font-bold text-slate-900">기본 결재선 정책 등록/수정</h2>
              <p className="mt-1 text-xs text-slate-500">
                중복 금액 구간과 결재자 공석은 저장 시 자동 차단됩니다. 변경은 신규 상신부터 적용됩니다.
              </p>
              <form onSubmit={handleSavePolicy} className="mt-4 space-y-3 text-xs">
                <div className="grid grid-cols-2 gap-2">
                  <label className="block font-medium">
                    정책 ID
                    <input
                      required
                      value={policyId}
                      onChange={(e) => setPolicyId(e.target.value)}
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                  <label className="block font-medium">
                    정책 이름
                    <input
                      value={policyName}
                      onChange={(e) => setPolicyName(e.target.value)}
                      placeholder="교육부 50만원 이하 지출"
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <label className="block font-medium">
                    문서 종류
                    <select
                      value={policyDocType}
                      onChange={(e) => setPolicyDocType(e.target.value as "EXPENSE" | "OFFICIAL" | "GENERAL")}
                      className="mt-1 w-full rounded-lg border border-slate-300 px-2.5 py-2"
                    >
                      <option value="EXPENSE">지출결의서 (EXPENSE)</option>
                      <option value="OFFICIAL">공문서 (OFFICIAL)</option>
                      <option value="GENERAL">일반 품의 (GENERAL)</option>
                    </select>
                  </label>
                  <label className="block font-medium">
                    대상 부서
                    <select
                      value={policyDeptId}
                      onChange={(e) => setPolicyDeptId(e.target.value)}
                      className="mt-1 w-full rounded-lg border border-slate-300 px-2.5 py-2"
                    >
                      {overview.departments.map((d) => (
                        <option key={d.id} value={d.id}>{d.name}</option>
                      ))}
                    </select>
                  </label>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <label className="block font-medium">
                    최소 금액 (원)
                    <input
                      type="number"
                      min={0}
                      required
                      value={policyMinAmount}
                      onChange={(e) => setPolicyMinAmount(e.target.value)}
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                  <label className="block font-medium">
                    최대 금액 (비우면 무제한)
                    <input
                      type="number"
                      min={0}
                      value={policyMaxAmount}
                      onChange={(e) => setPolicyMaxAmount(e.target.value)}
                      className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                    />
                  </label>
                </div>
                <label className="block font-medium">
                  결재자 UID 순서 (쉼표로 구분 · 결재 승인 권한자만 임명 가능) *
                  <input
                    required
                    value={policyApproverUids}
                    onChange={(e) => setPolicyApproverUids(e.target.value)}
                    placeholder="아래 후보를 클릭하거나 UID 입력"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2"
                  />
                </label>
                <div className="rounded-xl bg-slate-50 p-3">
                  <p className="mb-1.5 text-[11px] font-bold text-slate-700">
                    결재 승인 권한을 가진 후보 ({approverCandidates.length}명)
                  </p>
                  {approverCandidates.length === 0 ? (
                    <p className="text-[11px] text-amber-700">
                      선택한 부서에 <code>결재 승인</code> 권한이 있는 사용자가 없습니다. 먼저 사용자에게 결재 승인 역할을 부여하세요.
                    </p>
                  ) : (
                    <div className="flex flex-wrap gap-1.5">
                      {approverCandidates.map((u) => (
                        <button
                          key={u.uid}
                          type="button"
                          onClick={() =>
                            setPolicyApproverUids((prev) => {
                              const list = prev.split(",").map((s) => s.trim()).filter(Boolean);
                              if (list.includes(u.uid)) return prev;
                              return [...list, u.uid].join(", ");
                            })
                          }
                          className="rounded-lg bg-white px-2.5 py-1 text-[11px] font-semibold text-indigo-700 ring-1 ring-indigo-200 hover:bg-indigo-50"
                        >
                          + {u.displayName || u.uid}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <button type="submit" className="portal-primary w-full py-2.5 text-xs">
                  결재선 정책 저장
                </button>
              </form>
            </section>

            <section className="space-y-6">
              <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
                <h2 className="text-base font-bold text-slate-900">경계 금액 결재선 미리보기</h2>
                <div className="mt-3 grid grid-cols-3 gap-2 text-xs">
                  <select
                    value={simDocType}
                    onChange={(e) => setSimDocType(e.target.value as "EXPENSE" | "OFFICIAL" | "GENERAL")}
                    className="rounded-lg border border-slate-300 px-2 py-2"
                  >
                    <option value="EXPENSE">지출결의서</option>
                    <option value="OFFICIAL">공문서</option>
                    <option value="GENERAL">일반 품의</option>
                  </select>
                  <select
                    value={simDeptId}
                    onChange={(e) => setSimDeptId(e.target.value)}
                    className="rounded-lg border border-slate-300 px-2 py-2"
                  >
                    {overview.departments.map((d) => (
                      <option key={d.id} value={d.id}>{d.name}</option>
                    ))}
                  </select>
                  <input
                    type="number"
                    value={simAmount}
                    onChange={(e) => setSimAmount(e.target.value)}
                    placeholder="금액"
                    className="rounded-lg border border-slate-300 px-2.5 py-2"
                  />
                </div>
                <div className="mt-3 rounded-xl bg-slate-50 p-3 text-xs">
                  {simulatedPolicy ? (
                    <div className="space-y-1 text-emerald-800">
                      <p className="flex items-center gap-1 font-bold">
                        <CheckCircle2 className="h-4 w-4" /> 적용 정책: {simulatedPolicy.name} (v{simulatedPolicy.version})
                      </p>
                      <p>결재 순서: {simulatedPolicy.approverUids.join(" → ")}</p>
                    </div>
                  ) : (
                    <p className="text-amber-700">해당 조건에 매칭되는 결재선 정책이 없습니다.</p>
                  )}
                </div>
              </div>

              <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
                <h2 className="mb-3 text-base font-bold text-slate-900">등록된 결재선 ({overview.approvalPolicies.length})</h2>
                <div className="divide-y divide-slate-100 text-xs">
                  {overview.approvalPolicies.map((p) => (
                    <div key={p.id} className="py-2.5">
                      <p className="font-semibold text-slate-900">
                        {p.name} <span className="text-slate-400">({p.id} · v{p.version})</span>
                      </p>
                      <p className="text-slate-600">
                        {p.docType} · {p.departmentId} · {p.minAmount.toLocaleString()}원 ~{" "}
                        {p.maxAmount === null ? "무제한" : `${p.maxAmount.toLocaleString()}원`}
                      </p>
                      <p className="text-slate-500">결재자: {p.approverUids.join(" → ")}</p>
                    </div>
                  ))}
                </div>
              </div>
            </section>
          </div>
        )}

        {overview && tab === "audit" && (
          <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
            <h2 className="mb-4 text-base font-bold text-slate-900">교회 권한 · 결재 변경 이력</h2>
            {overview.auditLogs.length === 0 ? (
              <p className="text-sm text-slate-500">기록된 감사 이력이 없습니다.</p>
            ) : (
              <div className="divide-y divide-slate-100 text-xs">
                {overview.auditLogs.map((log) => (
                  <div key={log.id} className="flex flex-wrap justify-between gap-2 py-3">
                    <div>
                      <span className="font-bold text-slate-900">{log.action}</span>
                      <span className="ml-2 text-slate-500">실행자: {log.actorUid}</span>
                      {log.targetUid && <span className="ml-2 text-slate-500">대상: {log.targetUid}</span>}
                      <p className="mt-0.5 text-slate-600">사유: {log.reason || "-"}</p>
                    </div>
                    <span className="text-slate-400">{log.createdAt?.slice(0, 19).replace("T", " ")}</span>
                  </div>
                ))}
              </div>
            )}
          </section>
        )}
      </main>
    </div>
  );
}
