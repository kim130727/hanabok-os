import { useCallback, useEffect, useState } from "react";
import { Check, RefreshCw, ShieldCheck, X } from "lucide-react";
import { classifyError } from "../contracts/errors";
import type { LinkReviewPort } from "../contracts/ports";

export interface LinkRequestItem {
  request_id: number;
  user_id: number;
  display_name: string;
}

export interface MemberCandidateSummary {
  id: number;
  member_no?: string;
  name: string;
  birth_date?: string | null;
  address?: string;
}

export interface LinkReviewPanelProps {
  api: LinkReviewPort;
  /** Optional list of unlinked member candidates for quick reference in manager UI. */
  candidates?: MemberCandidateSummary[];
  /** Optional callback after an approve/reject decision completes. */
  onDecided?: (requestId: number, approved: boolean, memberId?: number) => void;
}

export function LinkReviewPanel({ api, candidates, onDecided }: LinkReviewPanelProps) {
  const [requests, setRequests] = useState<LinkRequestItem[]>([]);
  const [memberInputs, setMemberInputs] = useState<Record<number, string>>({});
  const [loading, setLoading] = useState(true);
  const [busyId, setBusyId] = useState<number | null>(null);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");

  const loadPending = useCallback(async () => {
    setLoading(true);
    setError("");
    try {
      const list = await api.pending();
      setRequests(list);
    } catch (err) {
      setError(classifyError(err).message);
    } finally {
      setLoading(false);
    }
  }, [api]);

  useEffect(() => {
    setRequests([]);
    setMemberInputs({});
    setError("");
    setNotice("");
    void loadPending();
  }, [api, loadPending]);

  async function handleApprove(req: LinkRequestItem) {
    const raw = (memberInputs[req.request_id] || "").trim();
    const memberId = Number(raw);
    if (!Number.isInteger(memberId) || memberId <= 0) {
      setError("승인할 대상 교인 번호(member_id)를 정수로 입력해 주세요.");
      return;
    }
    setBusyId(req.request_id);
    setError("");
    setNotice("");
    try {
      await api.decide(req.request_id, { approve: true, member_id: memberId });
      setNotice(`신청 #${req.request_id} (계정 #${req.user_id})를 교인 #${memberId}에 연결 승인했습니다.`);
      onDecided?.(req.request_id, true, memberId);
      await loadPending();
    } catch (err) {
      const classified = classifyError(err);
      if (classified.code === "NOT_FOUND") {
        setError(`교인 번호 #${memberId}를 찾을 수 없습니다. 교적 목록에서 번호를 다시 확인해 주세요.`);
      } else if (classified.code === "CONFLICT") {
        setError("이미 처리된 신청이거나 해당 계정/교인이 이미 다른 연결을 가지고 있습니다.");
        await loadPending();
      } else {
        setError(classified.message);
      }
    } finally {
      setBusyId(null);
    }
  }

  async function handleReject(req: LinkRequestItem) {
    setBusyId(req.request_id);
    setError("");
    setNotice("");
    try {
      await api.decide(req.request_id, { approve: false });
      setNotice(`신청 #${req.request_id} (계정 #${req.user_id})를 반려했습니다.`);
      onDecided?.(req.request_id, false);
      await loadPending();
    } catch (err) {
      const classified = classifyError(err);
      setError(
        classified.code === "CONFLICT"
          ? "이미 처리되었거나 만료된 연결 신청입니다."
          : classified.message,
      );
      await loadPending();
    } finally {
      setBusyId(null);
    }
  }

  return (
    <div className="hanabok-members space-y-4">
      <section className="hm-card p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <ShieldCheck className="w-4 h-4 text-indigo-600" aria-hidden="true" />
            <h2 className="text-base font-bold text-slate-900">연결 심사</h2>
          </div>
          <button
            type="button"
            disabled={loading || busyId !== null}
            onClick={() => void loadPending()}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-slate-300 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} aria-hidden="true" />
            새로고침
          </button>
        </div>

        {error && (
          <div role="alert" className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-sm">
            {error}
          </div>
        )}
        {notice && (
          <div role="status" className="p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm">
            {notice}
          </div>
        )}

        {candidates && candidates.length > 0 && (
          <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200 text-xs space-y-1.5">
            <div className="font-semibold text-slate-700">참고 — 연결 가능한 교적 후보</div>
            <div className="flex flex-wrap gap-2">
              {candidates.map((c) => (
                <span key={c.id} className="px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-slate-700">
                  교인 <strong>#{c.id}</strong> · {c.name}
                  {c.member_no ? ` (${c.member_no})` : ""}
                  {c.birth_date ? ` · ${c.birth_date}` : ""}
                </span>
              ))}
            </div>
          </div>
        )}

        {loading ? (
          <p className="py-6 text-center text-sm text-slate-400">심사 대기 목록을 불러오는 중...</p>
        ) : requests.length === 0 ? (
          <p className="py-8 text-center text-sm text-slate-400">현재 심사 대기 중인 교적 연결 신청이 없습니다.</p>
        ) : (
          <div className="space-y-3">
            {requests.map((req) => (
              <div
                key={req.request_id}
                className="p-4 rounded-xl border border-slate-200 bg-white flex flex-wrap items-center justify-between gap-3"
              >
                <div className="space-y-0.5">
                  <div className="text-sm font-semibold text-slate-900">
                    {req.display_name}{" "}
                    <span className="hm-badge ml-1">신청 #{req.request_id}</span>
                  </div>
                  <div className="text-xs text-slate-500">
                    <strong className="font-mono text-slate-700">user_id = {req.user_id}</strong>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <label className="inline-flex items-center gap-1.5 text-xs text-slate-600">
                    <span>교인 번호</span>
                    <input
                      type="number"
                      min={1}
                      value={memberInputs[req.request_id] ?? ""}
                      onChange={(e) =>
                        setMemberInputs((prev) => ({ ...prev, [req.request_id]: e.target.value }))
                      }
                      placeholder="예: 42"
                      className="w-24 px-2.5 py-1.5 rounded-lg border border-slate-300 text-sm font-mono bg-white"
                    />
                  </label>
                  <button
                    type="button"
                    disabled={busyId !== null}
                    onClick={() => void handleApprove(req)}
                    className="hm-btn-primary inline-flex items-center gap-1 px-3 py-1.5 text-xs"
                  >
                    <Check className="w-3.5 h-3.5" />
                    연결 승인
                  </button>
                  <button
                    type="button"
                    disabled={busyId !== null}
                    onClick={() => void handleReject(req)}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-rose-300 text-rose-700 text-xs font-medium hover:bg-rose-50 disabled:opacity-50"
                  >
                    <X className="w-3.5 h-3.5" />
                    반려
                  </button>
                </div>
              </div>
            ))}
          </div>
        )}
      </section>
    </div>
  );
}
