import { Suspense, lazy, useMemo } from "react";
import { PortalHeader, PortalHome } from "./Portal";
import { ShieldAlert } from "lucide-react";
import { createTenantErpApiRequest } from "../adapters/erpAdapter";
import { createTenantMembersPort } from "../adapters/membersAdapter";
import { createTenantOfficePort } from "../adapters/officeAdapter";
import { createTenantStorageClient } from "../storage/storageClient";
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

export function HanabokShell() {
  const {
    activeTenant,
    selectedChurchId,
    resolving,
    activeModule,
    firebase,
    user,
    access,
    authReady,
    accessLoading,
    selectChurch,
    signOut,
    getIdToken,
  } = useTenant();

  const storageClient = useMemo(
    () => (activeTenant ? createTenantStorageClient(activeTenant.id, getIdToken) : null),
    [activeTenant, getIdToken],
  );

  const officePort = useMemo(
    () =>
      activeTenant
        ? createTenantOfficePort(activeTenant, firebase, user, storageClient)
        : null,
    [activeTenant, firebase, user, storageClient],
  );

  const membersPort = useMemo(
    () => (activeTenant ? createTenantMembersPort(activeTenant, firebase) : null),
    [activeTenant, firebase],
  );

  const erpApiRequest = useMemo(
    () => (activeTenant ? createTenantErpApiRequest(activeTenant, firebase, user) : null),
    [activeTenant, firebase, user],
  );

  const path = window.location.pathname.replace(/\/+$/, "");
  const home = <><PortalHeader /><main><PortalHome /></main></>;
  if (path === "/register") return <Registration />;
  if (resolving) return <Entry><p role="status">교회 정보를 확인하고 있습니다…</p></Entry>;
  if (!activeTenant) {
    return selectedChurchId || activeModule || path === "/login" ? <ChurchLogin /> : home;
  }

  const settings = path.endsWith("/settings");
  const requiresLogin = !!activeModule || settings || path.endsWith("/login");
  if (!activeTenant.isDemo) {
    if (!firebase) {
      if (!requiresLogin) return home;
      return <Entry>
        <h1 className="text-xl font-bold">{activeTenant.name}</h1>
        <p>아직 교회 계정 연결이 완료되지 않았습니다. 교회 관리자에게 문의해 주세요.</p>
        <a className="portal-link w-full" href={loginPath(activeModule)}>다른 교회 선택</a>
        <a className="portal-primary w-full" href={`/c/demo${activeModule ? "/" + activeModule : ""}`}>체험하기</a>
      </Entry>;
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
    if (accessLoading) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm text-slate-500">
          교회 접근 권한을 확인하는 중입니다...
        </div>
      );
    }
    if (!access?.active) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4">
          <div className="max-w-md rounded-2xl border border-amber-200 bg-white p-8 text-center shadow-sm">
            <ShieldAlert className="mx-auto mb-3 h-10 w-10 text-amber-500" />
            <h2 className="text-lg font-bold text-slate-900">교회 관리자 승인 대기 중</h2>
            <p className="mt-2 text-sm text-slate-600">
              {activeTenant.name}의 계정은 확인되었으나 아직 업무 접근 권한이 활성화되지 않았습니다.
              교회 관리자에게 아래 UID를 전달해 주세요.
            </p>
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

  if (settings) {
    return user && access?.roles.includes("CHURCH_ADMIN")
      ? <ChurchSelector />
      : <Entry>교회 관리자만 설정을 열 수 있습니다.</Entry>;
  }

  return (
    <div className="flex min-h-screen flex-col bg-[#f6f9fc]">
      <PortalHeader />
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
            <HanabokOfficeWorkspace api={officePort} />
          )}
          {activeModule === "erp" && erpApiRequest && (
            <div className="erp-workspace mx-auto max-w-7xl p-4">
              <ErpWorkspace apiRequest={erpApiRequest} />
            </div>
          )}
          {activeModule === "members" && membersPort && (
            <div className="mx-auto max-w-7xl p-4">
              <MembersWorkspace api={membersPort} />
            </div>
          )}
        </Suspense>
      </main>
    </div>
  );
}
