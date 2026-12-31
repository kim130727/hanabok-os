import { Suspense, lazy, useEffect, useMemo, useState } from "react";
import { PortalHeader, PortalHome } from "./Portal";
import { CheckCircle2, ShieldAlert } from "lucide-react";
import { createTenantErpApiRequest, createTenantPaymentsPort } from "../adapters/erpAdapter";
import { createTenantMembersPort } from "../adapters/membersAdapter";
import { createTenantOfficePort } from "../adapters/officeAdapter";
import { adminApi } from "../admin/api";
import { LocalFileBar } from "../local/LocalFileBar";
import { createTenantStorageClient } from "../storage/storageClient";
import { canAccessModule } from "../tenant/permissions";
import { useTenant } from "../tenant/TenantContext";
import { AuthScreen } from "./AuthScreen";
import { ChurchLogin, Entry, Registration, loginPath } from "./Entry";
import { ChurchSelector } from "./ChurchSelector";

const HanabokOfficeWorkspace = lazy(() =>
  import("../modules/office/index").then((m) => ({
    default: m.HanabokOfficeWorkspace,
  })),
);
const ErpWorkspace = lazy(() =>
  import("../modules/erp/index").then((m) => ({
    default: m.ErpWorkspace,
  })),
);
const MembersWorkspace = lazy(() =>
  import("../modules/members/index").then((m) => ({
    default: m.MembersWorkspace,
  })),
);
const PlatformAdminPage = lazy(() =>
  import("../admin/PlatformAdminPage").then((m) => ({
    default: m.PlatformAdminPage,
  })),
);
const ChurchAdminPage = lazy(() =>
  import("../admin/ChurchAdminPage").then((m) => ({
    default: m.ChurchAdminPage,
  })),
);
const ApprovalsInboxPage = lazy(() =>
  import("../admin/ApprovalsInboxPage").then((m) => ({
    default: m.ApprovalsInboxPage,
  })),
);

export function HanabokShell() {
  const {
    activeTenant,
    selectedChurchId,
    routeKind,
    resolving,
    activeModule,
    firebase,
    user,
    access,
    authReady,
    accessLoading,
    selectChurch,
    refreshAccess,
    signOut,
    getIdToken,
  } = useTenant();

  const [inviteStatus, setInviteStatus] = useState<"idle" | "accepting" | "done" | "error">("idle");
  const [inviteMessage, setInviteMessage] = useState("");
  const [localReloadKey, setLocalReloadKey] = useState(0);

  // ?invite=inv-... 초대 링크로 로그인 완료 시 자동 초대 수락 처리
  useEffect(() => {
    if (!activeTenant || activeTenant.isDemo || !user || access?.active) return;
    const inviteId = new URLSearchParams(window.location.search).get("invite")?.trim();
    if (!inviteId || inviteStatus !== "idle") return;
    setInviteStatus("accepting");
    void adminApi
      .acceptInvitation(getIdToken, activeTenant.id, {
        inviteId,
        displayName: user.displayName ?? undefined,
      })
      .then(async () => {
        setInviteStatus("done");
        setInviteMessage("초대가 수락되어 교회 권한이 활성화되었습니다.");
        const url = new URL(window.location.href);
        url.searchParams.delete("invite");
        window.history.replaceState(null, "", url.pathname + url.search);
        await refreshAccess();
      })
      .catch((err) => {
        setInviteStatus("error");
        setInviteMessage(err instanceof Error ? err.message : "초대 수락에 실패했습니다.");
      });
  }, [activeTenant, user, access, inviteStatus, getIdToken, refreshAccess]);

  const storageClient = useMemo(
    () => (activeTenant ? createTenantStorageClient(activeTenant.id, getIdToken) : null),
    [activeTenant, getIdToken],
  );

  const officePort = useMemo(
    () =>
      activeTenant
        ? createTenantOfficePort(activeTenant, firebase, user, storageClient)
        : null,
    [activeTenant, firebase, user, storageClient, localReloadKey],
  );

  const membersPort = useMemo(
    () => (activeTenant ? createTenantMembersPort(activeTenant, firebase) : null),
    [activeTenant, firebase, localReloadKey],
  );

  const erpApiRequest = useMemo(
    () => (activeTenant ? createTenantErpApiRequest(activeTenant, firebase, user) : null),
    [activeTenant, firebase, user, localReloadKey],
  );

  const paymentsPort = useMemo(
    () => (activeTenant ? createTenantPaymentsPort(activeTenant, firebase, getIdToken) : null),
    [activeTenant, firebase, getIdToken, localReloadKey],
  );

  const path = window.location.pathname.replace(/\/+$/, "");

  // /admin: 하나복 플랫폼 최고관리자 센터
  if (routeKind === "platform-admin" || path === "/admin") {
    return (
      <Suspense
        fallback={
          <div className="flex min-h-screen items-center justify-center text-sm text-slate-500">
            플랫폼 관리자센터를 불러오는 중입니다…
          </div>
        }
      >
        <PlatformAdminPage />
      </Suspense>
    );
  }

  const home = (
    <>
      <PortalHeader />
      <main>
        <PortalHome />
      </main>
    </>
  );

  if (path === "/register") return <Registration />;
  if (resolving) return <Entry><p role="status">교회 정보를 확인하고 있습니다…</p></Entry>;
  if (!activeTenant) {
    return selectedChurchId || activeModule || path === "/login" ? <ChurchLogin /> : home;
  }

  const settings = routeKind === "settings" || path.endsWith("/settings");
  const isChurchAdminRoute = routeKind === "church-admin";
  const isApprovalsRoute = routeKind === "approvals";
  const hasInviteParam = Boolean(new URLSearchParams(window.location.search).get("invite"));
  const requiresLogin =
    !!activeModule ||
    settings ||
    isChurchAdminRoute ||
    isApprovalsRoute ||
    hasInviteParam ||
    path.endsWith("/login");

  if (!activeTenant.isDemo) {
    if (!firebase) {
      if (!requiresLogin) return home;
      return (
        <Entry>
          <h1 className="text-xl font-bold">{activeTenant.name}</h1>
          <p>아직 교회 계정 연결이 완료되지 않았습니다. 교회 관리자에게 문의해 주세요.</p>
          <a className="portal-link w-full" href={loginPath(activeModule)}>다른 교회 선택</a>
          <a className="portal-primary w-full" href={`/c/demo${activeModule ? "/" + activeModule : ""}`}>체험하기</a>
        </Entry>
      );
    }
    if (!authReady) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm text-slate-500">
          {activeTenant.name} 인증 상태를 확인하는 중입니다...
        </div>
      );
    }
    if (!user) {
      return requiresLogin ? <AuthScreen /> : home;
    }
    if (accessLoading || inviteStatus === "accepting") {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm text-slate-500">
          {inviteStatus === "accepting"
            ? "초대 코드를 확인하고 교회 소속을 활성화하는 중입니다..."
            : "교회 접근 권한을 확인하는 중입니다..."}
        </div>
      );
    }
    if (!access?.active) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
          <div className="max-w-md rounded-2xl border border-amber-200 bg-white p-8 text-center shadow-sm">
            {inviteStatus === "done" ? (
              <CheckCircle2 className="mx-auto mb-3 h-10 w-10 text-emerald-500" />
            ) : (
              <ShieldAlert className="mx-auto mb-3 h-10 w-10 text-amber-500" />
            )}
            <h2 className="text-lg font-bold text-slate-900">교회 관리자 승인 대기 중</h2>
            <p className="mt-2 text-sm text-slate-600">
              {activeTenant.name}의 계정은 확인되었으나 아직 업무 접근 권한이 활성화되지 않았습니다.
              교회 관리자에게 아래 UID를 전달해 주세요.
            </p>
            {inviteMessage && (
              <p className="mt-2 rounded-lg bg-rose-50 px-3 py-2 text-xs text-rose-700">
                {inviteMessage}
              </p>
            )}
            <code className="mt-4 block rounded-xl bg-slate-100 px-3 py-2 text-xs text-slate-800">
              {user.uid}
            </code>
            <div className="mt-6 flex justify-center gap-2">
              <button
                type="button"
                onClick={() => void signOut()}
                className="rounded-xl border border-slate-200 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                로그아웃
              </button>
              <button
                type="button"
                onClick={() => selectChurch(null)}
                className="rounded-xl bg-slate-900 px-4 py-2 text-xs font-semibold text-white hover:bg-teal-700"
              >
                다른 교회 선택
              </button>
            </div>
          </div>
        </div>
      );
    }
  }

  const isChurchAdminUser = Boolean(
    access?.roles.includes("CHURCH_ADMIN") ||
      access?.roleAssignments?.some((a) => a.roleId === "church_admin"),
  );

  if (isChurchAdminRoute) {
    if (activeTenant.isDemo) {
      return <Entry>로컬 모드에서는 관리자센터 없이 내 PC 파일로 직접 데이터를 관리합니다.</Entry>;
    }
    if (!isChurchAdminUser) {
      return <Entry>해당 교회의 관리자만 관리자센터를 열 수 있습니다.</Entry>;
    }
    return (
      <Suspense fallback={<div className="flex min-h-screen items-center justify-center text-sm text-slate-500">교회 관리자센터를 불러오는 중입니다…</div>}>
        <ChurchAdminPage />
      </Suspense>
    );
  }

  if (isApprovalsRoute) {
    return (
      <Suspense fallback={<div className="flex min-h-screen items-center justify-center text-sm text-slate-500">결재함을 불러오는 중입니다…</div>}>
        <ApprovalsInboxPage />
      </Suspense>
    );
  }

  if (settings) {
    return user && isChurchAdminUser
      ? <ChurchSelector />
      : <Entry>교회 관리자만 설정을 열 수 있습니다.</Entry>;
  }

  if (activeModule && !activeTenant.isDemo && !canAccessModule(access, activeModule, false)) {
    return (
      <div className="flex min-h-screen flex-col bg-[#f6f9fc]">
        <PortalHeader />
        <main className="mx-auto max-w-lg px-4 py-16">
          <div className="rounded-2xl border border-amber-200 bg-white p-8 text-center shadow-sm">
            <ShieldAlert className="mx-auto mb-3 h-10 w-10 text-amber-500" />
            <h2 className="text-lg font-bold text-slate-900">이 앱의 사용 권한이 없습니다</h2>
            <p className="mt-2 text-sm text-slate-600">
              {activeTenant.name}에서 현재 계정에 부여된 역할에는 <strong>{activeModule.toUpperCase()}</strong> 앱 사용 권한이 포함되어 있지 않습니다.
              필요한 경우 교회 관리자에게 권한 추가를 요청해 주세요.
            </p>
            <a href={`/c/${activeTenant.id}`} className="portal-primary mt-6 inline-flex px-5 py-2.5 text-sm">
              내 앱 목록으로 돌아가기
            </a>
          </div>
        </main>
      </div>
    );
  }

  return (
    <div className="flex min-h-screen flex-col bg-[#f6f9fc]">
      <PortalHeader />
      {activeTenant.isDemo && activeModule !== "office" && (
        <LocalFileBar onReload={() => setLocalReloadKey((k) => k + 1)} />
      )}
      <main className="flex-1">
        {!activeModule && <PortalHome />}
        <Suspense
          fallback={
            <div className="flex h-64 items-center justify-center text-sm text-slate-500">
              모듈을 불러오는 중입니다...
            </div>
          }
        >
          {activeModule === "office" && officePort && (
            <HanabokOfficeWorkspace key={`${activeTenant.id}:office:${localReloadKey}`} api={officePort} />
          )}
          {activeModule === "approvals" && (
            <ApprovalsInboxPage key={`${activeTenant.id}:approvals:${localReloadKey}`} embedded />
          )}
          {activeModule === "erp" && erpApiRequest && (
            <div className="erp-workspace mx-auto max-w-7xl p-4">
              <ErpWorkspace
                key={`${activeTenant.id}:erp:${localReloadKey}`}
                apiRequest={erpApiRequest}
                paymentsPort={paymentsPort ?? undefined}
              />
            </div>
          )}
          {activeModule === "members" && membersPort && (
            <div className="mx-auto max-w-7xl p-4">
              <MembersWorkspace key={`${activeTenant.id}:members:${localReloadKey}`} api={membersPort} />
            </div>
          )}
        </Suspense>
      </main>
    </div>
  );
}
