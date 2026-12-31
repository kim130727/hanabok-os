import { useCallback, useEffect, useState, type FormEvent } from "react";
import { Building2, CheckCircle2, Copy, KeyRound, PauseCircle, PlayCircle, Plus, Shield } from "lucide-react";
import { PortalHeader } from "../shell/Portal";
import { useTenant } from "../tenant/TenantContext";
import { adminApi, type AdminAuditLog, type AdminChurchSummary, type AdminInvitation } from "./api";

export function PlatformAdminPage() {
  const { user, authReady, platformAdmin, signIn, signUp, getIdToken, firebase } = useTenant();

  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [authMode, setAuthMode] = useState<"login" | "signup">("login");
  const [authError, setAuthError] = useState("");

  const [bootstrapSecret, setBootstrapSecret] = useState("");
  const [bootstrapName, setBootstrapName] = useState("");
  const [bootstrapped, setBootstrapped] = useState(false);

  const [churches, setChurches] = useState<AdminChurchSummary[]>([]);
  const [logs, setLogs] = useState<AdminAuditLog[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");

  // 신규 교회 등록 폼
  const [churchId, setChurchId] = useState("");
  const [name, setName] = useState("");
  const [subtitle, setSubtitle] = useState("");
  const [initialAdminEmail, setInitialAdminEmail] = useState("");
  const [initialAdminName, setInitialAdminName] = useState("");
  const [createdInvite, setCreatedInvite] = useState<AdminInvitation | null>(null);

  const loadData = useCallback(async () => {
    setLoading(true);
    setError("");
    try {
      const [cRes, lRes] = await Promise.all([
        adminApi.listChurches(getIdToken),
        adminApi.listPlatformAuditLogs(getIdToken),
      ]);
      setChurches(cRes.churches);
      setLogs(lRes.logs);
    } catch (err) {
      setError(err instanceof Error ? err.message : "운영 데이터를 불러오지 못했습니다.");
    } finally {
      setLoading(false);
    }
  }, [getIdToken]);

  useEffect(() => {
    if (user && (platformAdmin?.active || bootstrapped)) {
      void loadData();
    }
  }, [user, platformAdmin, bootstrapped, loadData]);

  async function handleAuth(e: FormEvent) {
    e.preventDefault();
    setAuthError("");
    try {
      if (authMode === "login") await signIn(email.trim(), password);
      else await signUp(email.trim(), password);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : "인증에 실패했습니다.");
    }
  }

  async function handleBootstrap(e: FormEvent) {
    e.preventDefault();
    setError("");
    setNotice("");
    try {
      await adminApi.bootstrapPlatformAdmin(getIdToken, {
        secret: bootstrapSecret.trim(),
        displayName: bootstrapName.trim() || undefined,
      });
      setBootstrapped(true);
      setNotice("최초 최고관리자 등록이 완료되었습니다. 운영 시크릿은 제거해 주세요.");
    } catch (err) {
      setError(err instanceof Error ? err.message : "최초 관리자 등록에 실패했습니다.");
    }
  }

  async function handleCreateChurch(e: FormEvent) {
    e.preventDefault();
    setError("");
    setNotice("");
    setCreatedInvite(null);
    try {
      const res = await adminApi.createChurch(getIdToken, {
        churchId: churchId.trim() || undefined,
        name: name.trim(),
        subtitle: subtitle.trim() || undefined,
        initialAdminEmail: initialAdminEmail.trim() || undefined,
        initialAdminName: initialAdminName.trim() || undefined,
      });
      setCreatedInvite(res.invitation);
      setChurchId("");
      setName("");
      setSubtitle("");
      setInitialAdminEmail("");
      setInitialAdminName("");
      setNotice(`${res.church.name}(${res.church.id}) 등록 및 최초 관리자 초대가 생성되었습니다.`);
      await loadData();
    } catch (err) {
      setError(err instanceof Error ? err.message : "교회 등록에 실패했습니다.");
    }
  }

  async function handleToggleStatus(c: AdminChurchSummary) {
    const nextStatus = c.status === "active" ? "suspended" : "active";
    try {
      await adminApi.updateChurchStatus(getIdToken, c.id, {
        status: nextStatus,
        reason: nextStatus === "suspended" ? "플랫폼 운영자 중지 처리" : "플랫폼 운영자 재개 처리",
      });
      await loadData();
    } catch (err) {
      setError(err instanceof Error ? err.message : "상태 변경에 실패했습니다.");
    }
  }

  if (!firebase) {
    return (
      <div className="min-h-screen bg-slate-50">
        <PortalHeader />
        <main className="mx-auto max-w-xl px-4 py-16">
          <div className="rounded-2xl border border-amber-200 bg-white p-8 shadow-sm">
            <h1 className="text-xl font-bold text-slate-900">통합 Firebase 연결 대기</h1>
            <p className="mt-2 text-sm text-slate-600">
              <code>UNIFIED_FIREBASE_PUBLIC_JSON</code> 또는 <code>VITE_HANABOK_FIREBASE_JSON</code> 설정이
              완료되면 <code>/admin</code> 플랫폼 관리자센터를 사용할 수 있습니다.
            </p>
          </div>
        </main>
      </div>
    );
  }

  if (!authReady) {
    return <div className="flex min-h-screen items-center justify-center text-sm text-slate-500">인증 상태를 확인하는 중입니다…</div>;
  }

  if (!user) {
    return (
      <div className="min-h-screen bg-slate-50">
        <PortalHeader />
        <main className="mx-auto max-w-md px-4 py-16">
          <div className="rounded-2xl border border-slate-200 bg-white p-8 shadow-sm">
            <div className="mb-4 flex items-center gap-2 text-teal-700">
              <Shield className="h-5 w-5" />
              <span className="text-xs font-bold uppercase">Hanabok Platform Admin</span>
            </div>
            <h1 className="text-2xl font-bold text-slate-900">하나복 최고관리자 로그인</h1>
            <form onSubmit={handleAuth} className="mt-5 space-y-4">
              {authError && <p className="rounded-xl bg-rose-50 px-3 py-2 text-xs text-rose-700">{authError}</p>}
              <input
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="운영자 이메일"
                className="w-full rounded-xl border border-slate-300 px-3 py-2.5 text-sm"
              />
              <input
                type="password"
                required
                minLength={6}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="비밀번호 (6자 이상)"
                className="w-full rounded-xl border border-slate-300 px-3 py-2.5 text-sm"
              />
              <button type="submit" className="portal-primary w-full py-2.5 text-sm">
                {authMode === "login" ? "로그인" : "계정 생성"}
              </button>
              <button
                type="button"
                onClick={() => setAuthMode(authMode === "login" ? "signup" : "login")}
                className="w-full text-center text-xs text-slate-500 hover:underline"
              >
                {authMode === "login" ? "최초 운영자 계정 만들기" : "기존 계정으로 로그인"}
              </button>
            </form>
          </div>
        </main>
      </div>
    );
  }

  const isAdmin = Boolean(platformAdmin?.active || bootstrapped);

  return (
    <div className="min-h-screen bg-slate-50">
      <PortalHeader />
      <main className="mx-auto max-w-6xl px-4 py-8">
        <div className="mb-6 flex flex-wrap items-center justify-between gap-4">
          <div>
            <p className="text-xs font-semibold uppercase tracking-wide text-teal-700">
              /admin · 하나복 최고관리자 센터
            </p>
            <h1 className="text-2xl font-bold text-slate-900">플랫폼 교회 및 운영 관리</h1>
            <p className="mt-1 text-xs text-slate-500">
              플랫폼 운영 권한만으로는 개별 교회의 교적·재정·문서를 열람할 수 없습니다.
            </p>
          </div>
          <span className="rounded-xl bg-white px-3 py-1.5 text-xs text-slate-600 ring-1 ring-slate-200">
            계정: {user.email ?? user.uid}
          </span>
        </div>

        {error && <div className="mb-4 rounded-xl bg-rose-50 px-4 py-3 text-sm text-rose-700">{error}</div>}
        {notice && <div className="mb-4 rounded-xl bg-emerald-50 px-4 py-3 text-sm text-emerald-800">{notice}</div>}

        {!isAdmin ? (
          <section className="max-w-lg rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
            <div className="flex items-center gap-2 text-slate-900">
              <KeyRound className="h-5 w-5 text-teal-600" />
              <h2 className="text-lg font-bold">최초 최고관리자 1회 등록</h2>
            </div>
            <p className="mt-2 text-xs text-slate-600">
              일반 가입에서는 운영자로 승격할 수 없습니다. 신뢰 서버에 설정한 <code>BOOTSTRAP_ADMIN_SECRET</code>으로
              최초 1회만 등록합니다.
            </p>
            <form onSubmit={handleBootstrap} className="mt-4 space-y-3">
              <input
                type="text"
                value={bootstrapName}
                onChange={(e) => setBootstrapName(e.target.value)}
                placeholder="표시 이름 (예: 하나복 운영자)"
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
              />
              <input
                type="password"
                required
                value={bootstrapSecret}
                onChange={(e) => setBootstrapSecret(e.target.value)}
                placeholder="BOOTSTRAP_ADMIN_SECRET"
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm"
              />
              <button type="submit" className="portal-primary w-full py-2.5 text-sm">
                최초 최고관리자 지정
              </button>
            </form>
          </section>
        ) : (
          <div className="grid gap-6 lg:grid-cols-3">
            {/* 신규 교회 등록 */}
            <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
              <h2 className="flex items-center gap-2 text-base font-bold text-slate-900">
                <Plus className="h-4 w-4 text-teal-600" />새 교회 등록 및 최초 관리자 초대
              </h2>
              <form onSubmit={handleCreateChurch} className="mt-4 space-y-3">
                <label className="block text-xs font-medium text-slate-700">
                  교회 이름 *
                  <input
                    required
                    value={name}
                    onChange={(e) => setName(e.target.value)}
                    placeholder="예: 은혜교회"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  교회 코드 (비우면 서버 자동 발급)
                  <input
                    value={churchId}
                    onChange={(e) => setChurchId(e.target.value)}
                    placeholder="예: grace-church"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  지역/설명
                  <input
                    value={subtitle}
                    onChange={(e) => setSubtitle(e.target.value)}
                    placeholder="예: 서울 강남"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  최초 교회 관리자 이메일
                  <input
                    type="email"
                    value={initialAdminEmail}
                    onChange={(e) => setInitialAdminEmail(e.target.value)}
                    placeholder="admin@church.org"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  최초 교회 관리자 이름
                  <input
                    value={initialAdminName}
                    onChange={(e) => setInitialAdminName(e.target.value)}
                    placeholder="홍길동 목사"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <button type="submit" className="portal-primary w-full py-2.5 text-sm">
                  교회 등록 및 템플릿 초기화
                </button>
              </form>

              {createdInvite && (
                <div className="mt-4 rounded-xl border border-teal-200 bg-teal-50 p-3 text-xs text-teal-900">
                  <p className="flex items-center gap-1 font-bold">
                    <CheckCircle2 className="h-4 w-4" /> 최초 교회 관리자 초대 링크
                  </p>
                  <code className="mt-1 block break-all rounded bg-white px-2 py-1.5 text-[11px]">
                    {`${window.location.origin}/c/${createdInvite.churchId}/login?invite=${createdInvite.id}`}
                  </code>
                  <button
                    type="button"
                    onClick={() =>
                      void navigator.clipboard.writeText(
                        `${window.location.origin}/c/${createdInvite.churchId}/login?invite=${createdInvite.id}`,
                      )
                    }
                    className="mt-2 inline-flex items-center gap-1 font-semibold text-teal-700 hover:underline"
                  >
                    <Copy className="h-3.5 w-3.5" /> 초대 링크 복사
                  </button>
                </div>
              )}
            </section>

            {/* 등록된 교회 목록 및 운영자 변경 이력 */}
            <section className="space-y-6 lg:col-span-2">
              <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
                <div className="mb-4 flex items-center justify-between">
                  <h2 className="flex items-center gap-2 text-base font-bold text-slate-900">
                    <Building2 className="h-4 w-4 text-teal-600" />
                    등록 교회 ({churches.length})
                  </h2>
                  <button
                    type="button"
                    onClick={() => void loadData()}
                    className="text-xs font-medium text-teal-700 hover:underline"
                  >
                    새로고침
                  </button>
                </div>
                {loading ? (
                  <p className="text-sm text-slate-500">불러오는 중…</p>
                ) : churches.length === 0 ? (
                  <p className="text-sm text-slate-500">등록된 교회가 없습니다.</p>
                ) : (
                  <div className="divide-y divide-slate-100">
                    {churches.map((c) => (
                      <div key={c.id} className="flex flex-wrap items-center justify-between gap-3 py-3">
                        <div>
                          <div className="flex items-center gap-2">
                            <span className="font-bold text-slate-900">{c.name}</span>
                            <code className="rounded bg-slate-100 px-1.5 py-0.5 text-xs text-slate-600">
                              {c.id}
                            </code>
                            <span
                              className={`rounded-full px-2 py-0.5 text-[11px] font-semibold ${
                                c.status === "active"
                                  ? "bg-emerald-50 text-emerald-700"
                                  : "bg-amber-50 text-amber-700"
                              }`}
                            >
                              {c.status}
                            </span>
                          </div>
                          <p className="text-xs text-slate-500">
                            {c.subtitle || "설명 없음"} · 스키마 v{c.schemaVersion} · {c.storageProvider.toUpperCase()}
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={() => void handleToggleStatus(c)}
                          className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                        >
                          {c.status === "active" ? (
                            <>
                              <PauseCircle className="h-3.5 w-3.5 text-amber-600" /> 중지
                            </>
                          ) : (
                            <>
                              <PlayCircle className="h-3.5 w-3.5 text-emerald-600" /> 재개
                            </>
                          )}
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
                <h2 className="mb-3 text-base font-bold text-slate-900">플랫폼 운영자 변경 이력</h2>
                {logs.length === 0 ? (
                  <p className="text-sm text-slate-500">기록된 이력이 없습니다.</p>
                ) : (
                  <ul className="divide-y divide-slate-100 text-xs">
                    {logs.slice(0, 20).map((log) => (
                      <li key={log.id} className="flex flex-wrap justify-between gap-2 py-2.5">
                        <div>
                          <span className="font-semibold text-slate-800">{log.action}</span>
                          {log.churchId && (
                            <span className="ml-2 rounded bg-slate-100 px-1.5 py-0.5 text-slate-600">
                              {log.churchId}
                            </span>
                          )}
                          <p className="text-slate-500">{log.reason}</p>
                        </div>
                        <span className="text-slate-400">{log.createdAt?.slice(0, 19).replace("T", " ")}</span>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            </section>
          </div>
        )}
      </main>
    </div>
  );
}
