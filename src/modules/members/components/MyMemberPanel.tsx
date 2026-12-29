import { useCallback, useEffect, useState } from "react";
import { AlertTriangle, CheckCircle2, Clock, Link2, RefreshCw, ShieldAlert, UserCheck } from "lucide-react";
import { classifyError } from "../contracts/errors";
import type { HostContext, LinkState, MembersPort, MyMember } from "../contracts/ports";

export interface MyMemberPanelProps {
  api: MembersPort;
  host?: HostContext;
  /** Optional account summary from the host session (display-only). */
  accountInfo?: {
    username?: string;
    email?: string;
    roles?: string[];
  };
  /** Optional callback fired after a successful address update or link load. */
  onMemberUpdated?: (member: MyMember) => void;
}

export function MyMemberPanel({ api, host, accountInfo, onMemberUpdated }: MyMemberPanelProps) {
  const [linkState, setLinkState] = useState<LinkState | null>(null);
  const [loading, setLoading] = useState(true);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [errorCode, setErrorCode] = useState("");
  const [notice, setNotice] = useState("");

  const [draftAddress, setDraftAddress] = useState("");
  const [conflictLatest, setConflictLatest] = useState<MyMember | null>(null);

  const userKey = host?.user?.id ?? null;

  const loadMine = useCallback(
    async (options?: { preserveDraft?: boolean }) => {
      setLoading(true);
      setError("");
      setErrorCode("");
      try {
        const res = await api.readMine();
        setLinkState(res);
        if (res.state === "LINKED") {
          if (!options?.preserveDraft) {
            setDraftAddress(res.member.address);
          }
          onMemberUpdated?.(res.member);
        } else if (!options?.preserveDraft) {
          setDraftAddress("");
        }
      } catch (err) {
        const classified = classifyError(err);
        setErrorCode(classified.code);
        setError(classified.message);
      } finally {
        setLoading(false);
      }
    },
    [api, onMemberUpdated],
  );

  // Clear previous user state whenever host user or api instance changes.
  useEffect(() => {
    setLinkState(null);
    setDraftAddress("");
    setConflictLatest(null);
    setError("");
    setErrorCode("");
    setNotice("");
    void loadMine();
  }, [api, userKey, loadMine]);

  async function handleRequestLink() {
    setBusy(true);
    setError("");
    setErrorCode("");
    setNotice("");
    try {
      await api.requestLink();
      setNotice("교적 연결 신청이 접수되었습니다. 교적 담당자 확인 후 내 교적 정보가 표시됩니다.");
      await loadMine();
    } catch (err) {
      const classified = classifyError(err);
      setErrorCode(classified.code);
      setError(
        classified.code === "CONFLICT"
          ? "이미 연결 신청이 접수되었거나 교적이 연결된 상태입니다."
          : classified.message,
      );
      await loadMine();
    } finally {
      setBusy(false);
    }
  }

  async function handleSaveAddress(e: React.FormEvent, expectedUpdatedAtOverride?: string) {
    e.preventDefault();
    if (linkState?.state !== "LINKED") return;
    const expected = expectedUpdatedAtOverride ?? linkState.member.updated_at;
    setBusy(true);
    setError("");
    setErrorCode("");
    setNotice("");
    try {
      const updated = await api.changeMyAddress(draftAddress, expected);
      setLinkState({ state: "LINKED", member: updated });
      setDraftAddress(updated.address);
      setConflictLatest(null);
      setNotice("개인 주소가 저장되었습니다. 담당자 교적 화면에도 동일하게 반영됩니다.");
      onMemberUpdated?.(updated);
    } catch (err) {
      const classified = classifyError(err);
      setErrorCode(classified.code);
      if (classified.code === "CONFLICT") {
        // Preserve draftAddress and fetch latest server record for side-by-side comparison.
        setError("다른 곳에서 교적 정보가 먼저 수정되었습니다. 작성 중인 주소를 보존했으니 최신 정보와 비교해 주세요.");
        try {
          const latest = await api.readMine();
          if (latest.state === "LINKED") {
            setConflictLatest(latest.member);
            setLinkState(latest);
          } else {
            setLinkState(latest);
            setConflictLatest(null);
          }
        } catch {
          // Keep original conflict error visible
        }
      } else {
        setError(classified.message);
      }
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="hanabok-members space-y-4">
      <section className="hm-card p-6 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <UserCheck className="w-4 h-4 text-indigo-600 shrink-0" aria-hidden="true" />
            <h2 className="text-base font-bold text-slate-900">내 교적</h2>
            <span className="text-xs text-slate-500">
              {host?.user?.display_name ?? accountInfo?.username ?? ""}
              {host?.user?.id ? ` (#${host.user.id})` : ""}
            </span>
          </div>
          <button
            type="button"
            disabled={loading || busy}
            onClick={() => void loadMine()}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-slate-300 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} aria-hidden="true" />
            새로고침
          </button>
        </div>

        {error && (
          <div
            role="alert"
            className="p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-rose-800 text-sm flex items-start gap-2"
          >
            <ShieldAlert className="w-4 h-4 shrink-0 mt-0.5" />
            <div className="space-y-1">
              <p>{error}</p>
              {errorCode === "NETWORK" && (
                <button
                  type="button"
                  onClick={() => void loadMine({ preserveDraft: true })}
                  className="text-xs font-semibold underline"
                >
                  다시 시도
                </button>
              )}
            </div>
          </div>
        )}

        {notice && (
          <div role="status" className="p-3.5 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm">
            {notice}
          </div>
        )}

        {loading && !linkState ? (
          <div className="py-8 text-center text-sm text-slate-400">내 교적 상태를 확인하는 중...</div>
        ) : !linkState ? (
          <div className="py-6 text-center text-sm text-slate-500">
            교적 상태를 불러오지 못했습니다. 새로고침을 눌러 다시 확인해 주세요.
          </div>
        ) : linkState.state === "UNLINKED" ? (
          <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2 text-slate-800 font-semibold text-sm">
              <Link2 className="w-4 h-4 text-indigo-600" aria-hidden="true" />
              교적 미연결
            </div>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleRequestLink()}
              className="hm-btn-primary inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs"
            >
              <Link2 className="w-3.5 h-3.5" aria-hidden="true" />
              {busy ? "신청 중..." : "연결 신청"}
            </button>
          </div>
        ) : linkState.state === "PENDING" ? (
          <div className="p-4 rounded-lg bg-amber-50 border border-amber-200 flex items-center gap-2 text-amber-900 font-semibold text-sm">
            <Clock className="w-4 h-4" aria-hidden="true" />
            교적 연결 심사 대기 중
          </div>
        ) : linkState.state === "REJECTED" ? (
          <div className="p-4 rounded-lg bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2 text-rose-900 font-semibold text-sm">
              <AlertTriangle className="w-4 h-4" aria-hidden="true" />
              연결 신청 반려됨
            </div>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleRequestLink()}
              className="hm-btn-primary inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs"
            >
              <Link2 className="w-3.5 h-3.5" aria-hidden="true" />
              {busy ? "재신청 중..." : "다시 신청"}
            </button>
          </div>
        ) : linkState.state === "LINKED" ? (
          <div className="space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-2 p-3.5 rounded-xl bg-emerald-50 border border-emerald-200">
              <div className="flex items-center gap-2 text-emerald-900 text-sm font-semibold">
                <CheckCircle2 className="w-4 h-4 text-emerald-700" />
                교적 연결 완료 (교인 #{linkState.member.id})
              </div>
              <span className="text-xs text-emerald-800 font-mono">
                최종 수정: {new Date(linkState.member.updated_at).toLocaleString("ko-KR")}
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-sm">
              <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
                <div className="text-xs text-slate-500 mb-1">성명 (교적 원본 · 읽기 전용)</div>
                <div className="font-semibold text-slate-900">{linkState.member.name}</div>
              </div>
              <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
                <div className="text-xs text-slate-500 mb-1">생년월일 (교적 원본 · 읽기 전용)</div>
                <div className="font-semibold text-slate-900">{linkState.member.birth_date || "미등록"}</div>
                <p className="text-[11px] text-slate-500 mt-1">정정이 필요한 경우 교적 담당자에게 요청해 주세요.</p>
              </div>
            </div>

            {conflictLatest && (
              <div className="p-4 rounded-xl bg-amber-50 border border-amber-300 space-y-3 text-sm">
                <div className="font-semibold text-amber-900 flex items-center gap-1.5">
                  <AlertTriangle className="w-4 h-4" />
                  동시 수정 충돌 확인 (409)
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div className="p-3 rounded-lg bg-white border border-amber-200">
                    <div className="text-xs text-slate-500 mb-1">내가 작성 중인 주소</div>
                    <div className="font-medium text-slate-900">{draftAddress || "(비어 있음)"}</div>
                  </div>
                  <div className="p-3 rounded-lg bg-white border border-amber-200">
                    <div className="text-xs text-slate-500 mb-1">서버 최신 주소</div>
                    <div className="font-medium text-slate-900">{conflictLatest.address || "(비어 있음)"}</div>
                  </div>
                </div>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    disabled={busy}
                    onClick={(e) => void handleSaveAddress(e, conflictLatest.updated_at)}
                    className="px-3 py-1.5 rounded-lg bg-amber-700 text-white text-xs font-semibold hover:bg-amber-800"
                  >
                    내 작성 주소로 다시 저장
                  </button>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => {
                      setDraftAddress(conflictLatest.address);
                      setConflictLatest(null);
                      setError("");
                      setNotice("서버의 최신 주소로 입력란을 갱신했습니다.");
                    }}
                    className="px-3 py-1.5 rounded-lg border border-amber-400 text-amber-900 text-xs font-semibold hover:bg-amber-100"
                  >
                    서버 최신 주소 유지
                  </button>
                </div>
              </div>
            )}

            <form onSubmit={(e) => void handleSaveAddress(e)} className="space-y-3 pt-2 border-t border-slate-200">
              <label className="block space-y-1.5">
                <span className="text-sm font-semibold text-slate-800">개인 주소 (본인 직접 수정 가능)</span>
                <input
                  type="text"
                  value={draftAddress}
                  onChange={(e) => setDraftAddress(e.target.value)}
                  placeholder="거주 중인 주소를 입력해 주세요"
                  className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 bg-white text-sm"
                />
                <span className="block text-xs text-slate-500">
                  세대 대표 주소는 다른 가족에게 영향을 주므로 덮어쓰지 않으며, 본인 개인 주소만 저장됩니다.
                </span>
              </label>
              <div className="flex items-center gap-2">
                <button
                  type="submit"
                  disabled={busy}
                  className="hm-btn-primary px-4 py-2 text-sm"
                >
                  {busy ? "저장 중..." : "개인 주소 저장"}
                </button>
                <button
                  type="button"
                  disabled={busy || draftAddress === linkState.member.address}
                  onClick={() => {
                    setDraftAddress(linkState.member.address);
                    setConflictLatest(null);
                    setError("");
                  }}
                  className="px-3 py-2 rounded-xl border border-slate-300 text-sm text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                >
                  변경 취소
                </button>
              </div>
            </form>
          </div>
        ) : null}
      </section>
    </div>
  );
}
