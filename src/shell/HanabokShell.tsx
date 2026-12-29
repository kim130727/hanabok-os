import { Suspense, lazy, useMemo } from "react";
import {
  ArrowLeftRight,
  Building2,
  Calculator,
  FileText,
  HardDrive,
  LogOut,
  ShieldAlert,
  Users,
} from "lucide-react";
import { createTenantErpApiRequest } from "../adapters/erpAdapter";
import { createTenantMembersPort } from "../adapters/membersAdapter";
import { createTenantOfficePort } from "../adapters/officeAdapter";
import { createTenantStorageClient } from "../storage/storageClient";
import { useTenant } from "../tenant/TenantContext";
import type { HanabokModuleId } from "../tenant/types";
import { AuthScreen } from "./AuthScreen";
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

const MODULE_TABS: Array<{ id: HanabokModuleId; label: string; icon: typeof FileText }> = [
  { id: "office", label: "오피스 (문서)", icon: FileText },
  { id: "erp", label: "재정 · ERP", icon: Calculator },
  { id: "members", label: "교적관리", icon: Users },
];

export function HanabokShell() {
  const {
    activeTenant,
    activeModule,
    setActiveModule,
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

  if (!activeTenant) {
    return <ChurchSelector />;
  }

  // Firebase가 연결된 실제 교회는 로그인 필수
  if (firebase && !activeTenant.isDemo) {
    if (!authReady) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm text-slate-500">
          {activeTenant.name} 인증 상태를 확인하는 중입니다...
        </div>
      );
    }
    if (!user) {
      return <AuthScreen />;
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

  return (
    <div className="flex min-h-screen flex-col bg-slate-50">
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur">
        <div className="mx-auto flex h-14 max-w-[1600px] items-center justify-between gap-4 px-4">
          <div className="flex items-center gap-3">
            <div
              className="flex h-8 w-8 items-center justify-center rounded-lg text-white"
              style={{ backgroundColor: activeTenant.accentColor ?? "#0f766e" }}
            >
              <Building2 className="h-4 w-4" />
            </div>
            <div className="leading-tight">
              <div className="flex items-center gap-2">
                <span className="text-sm font-bold text-slate-900">{activeTenant.name}</span>
                <span className="inline-flex items-center gap-1 rounded-md bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-600">
                  <HardDrive className="h-3 w-3 text-teal-600" />
                  {activeTenant.storageProvider.toUpperCase()}
                </span>
              </div>
              <span className="text-[11px] text-slate-500">
                하나복 OS · {firebase ? `DB: ${firebase.projectId}` : "로컬 체험 모드"}
              </span>
            </div>
          </div>

          <nav className="flex items-center gap-1 rounded-xl bg-slate-100 p-1">
            {MODULE_TABS.map((tab) => {
              const Icon = tab.icon;
              const isActive = activeModule === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveModule(tab.id)}
                  className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                    isActive
                      ? "bg-white text-slate-900 shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" />
                  {tab.label}
                </button>
              );
            })}
          </nav>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => selectChurch(null)}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
            >
              <ArrowLeftRight className="h-3.5 w-3.5" />
              교회 전환
            </button>
            {user && (
              <button
                type="button"
                onClick={() => void signOut()}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-rose-50 hover:text-rose-700"
              >
                <LogOut className="h-3.5 w-3.5" />
                로그아웃
              </button>
            )}
          </div>
        </div>
      </header>

      <main className="flex-1">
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
            <div className="mx-auto max-w-7xl p-4">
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
