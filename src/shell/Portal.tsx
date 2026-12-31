import { ArrowLeftRight, ArrowRight, Church, LayoutGrid, LogOut } from "lucide-react";
import { canAccessModule } from "../tenant/permissions";
import { useTenant } from "../tenant/TenantContext";
import "./portal.css";

export const modules = [
  {
    id: "office",
    name: "Office",
    eyebrow: "HANABOK OFFICE",
    title: "Hanabok Office",
    label: "문서 관리",
    tags: "#문서 #시트 #RustWASM",
    description: "문서를 작성하고 사역에 필요한 자료를 한곳에서 관리하세요.",
    status: "active",
    icon: "/icons/module-office.png",
  },
  {
    id: "approvals",
    name: "전자결재",
    eyebrow: "HANABOK APPROVAL",
    title: "Hanabok 전자결재",
    label: "결재 · 상신",
    tags: "#지출결의 #결재함 #자동연동",
    description: "지출결의서와 공문을 상신하고 결재함에서 승인·반려하세요. 승인된 지출은 ERP 지급대기함으로 자동 전달됩니다.",
    status: "active",
    icon: "/icons/module-erp.png",
  },
  {
    id: "erp",
    name: "ERP",
    eyebrow: "HANABOK ERP",
    title: "Hanabok ERP",
    label: "재정 · 지급",
    tags: "#예산 #지급대기함 #회계전표",
    description: "예산과 지출, 최종 승인된 지급 대기함, 헌금·복식부기까지 교회 재정을 관리하세요.",
    status: "active",
    icon: "/icons/module-erp.png",
  },
  {
    id: "members",
    name: "Members",
    eyebrow: "HANABOK MEMBERS",
    title: "Hanabok Members",
    label: "교적 관리",
    tags: "#교적 #부서 #출석관리",
    description: "성도와 새가족을 등록하고 공동체별 출석을 확인하세요.",
    status: "active",
    icon: "/icons/module-members.png",
  },
] as const;

export function Brand() {
  return (
    <span className="inline-flex items-center gap-2.5 text-[21px] font-bold tracking-tight text-[#153663]">
      <img
        src="/icons/hanabok-logo.png"
        alt=""
        width={36}
        height={36}
        className="h-9 w-9 shrink-0 object-contain"
      />
      <span>하나복 OS</span>
    </span>
  );
}

export function PortalHeader() {
  const { activeTenant, activeModule, setActiveModule, signOut, user, access, platformAdmin } = useTenant();
  const isChurchAdmin = Boolean(
    access?.roles.includes("CHURCH_ADMIN") ||
      access?.roleAssignments?.some((a) => a.roleId === "church_admin"),
  );
  const visibleModules =
    activeTenant && !activeTenant.isDemo && user && access?.active
      ? modules.filter((m) => canAccessModule(access, m.id, false))
      : modules;
  return (
    <header className="portal-header sticky top-0 z-30 border-b border-slate-200/80 bg-white/95 backdrop-blur-md">
      <div className="portal-bar">
        <button className="portal-brand" onClick={() => setActiveModule(null)} aria-label="하나복 OS 홈">
          <Brand />
          {activeTenant && <span className="portal-mobile-church">{activeTenant.name}</span>}
        </button>
        {activeTenant && activeModule && (
          <nav aria-label="업무 앱" className="portal-apps">
            <button onClick={() => setActiveModule(null)}>
              <LayoutGrid size={16} />
              전체 앱
            </button>
            {visibleModules.map(({ id, name, icon }) => (
              <button
                key={id}
                aria-current={id === activeModule ? "page" : undefined}
                onClick={() => setActiveModule(id)}
              >
                <img src={icon} alt="" width={18} height={18} className="h-[18px] w-[18px] rounded-[4px] object-cover" />
                {name}
              </button>
            ))}
          </nav>
        )}
        <div className="portal-account">
          {!activeTenant ? (
            <>
              {platformAdmin?.active && <a href="/admin">플랫폼 관리</a>}
              <a href="/register">교회 등록</a>
              <a className="portal-primary" href="/login">로그인</a>
            </>
          ) : (
            <>
              <span className="portal-church" title={activeTenant.name}>
                <Church size={17} />
                <span>{activeTenant.name}</span>
              </span>
              {activeTenant.isDemo ? (
                <a href="/welcome">로컬 모드 종료</a>
              ) : (
                <>
                  <a href="/login">
                    <ArrowLeftRight size={15} />
                    교회 전환
                  </a>
                  {!user && (
                    <a className="portal-primary" href={`/c/${activeTenant.id}/login`}>
                      로그인
                    </a>
                  )}
                  {user && isChurchAdmin && (
                    <a href={`/c/${activeTenant.id}/admin`}>교회 관리</a>
                  )}
                  {platformAdmin?.active && <a href="/admin">플랫폼 관리</a>}
                </>
              )}
            </>
          )}
          {user && (
            <button aria-label="로그아웃" onClick={() => void signOut()}>
              <LogOut size={17} />
              <span className="hidden xl:block">로그아웃</span>
            </button>
          )}
        </div>
      </div>
    </header>
  );
}

export function PortalHome() {
  const { access, user, activeTenant, setActiveModule } = useTenant();
  const guest = !user && !activeTenant?.isDemo;
  const name = access?.displayName || user?.displayName;
  const visibleModules =
    activeTenant && !activeTenant.isDemo && user && access?.active
      ? modules.filter((m) => canAccessModule(access, m.id, false))
      : modules;
  return (
    <div className="portal-home mx-auto max-w-[1360px] px-5 sm:px-9">
      <div className="portal-hero">
        <h1 className="text-3xl font-bold tracking-tight text-[#142e52] sm:text-4xl">
          {guest ? activeTenant?.name || "교회와 공동체를 위한 하나복 OS" : `안녕하세요${name ? ", " + name + "님" : ""}`}
        </h1>
        <p className="mt-3 text-[15px] text-slate-600 sm:text-base">
          {guest ? "문서 작성부터 전자결재, 교회 재정, 교적 관리까지 한곳에서 시작하세요." : "오늘 사용할 업무 앱을 선택해 주세요."}
        </p>
      </div>

      <div className="mt-9 grid gap-6 sm:grid-cols-2 lg:grid-cols-4">
        {visibleModules.map(({ id, name, eyebrow, title, label, tags, description, status, icon }) => (
          <button
            className={`portal-card portal-${id}`}
            key={id}
            onClick={() => (activeTenant ? setActiveModule(id) : window.location.assign(`/login?module=${id}`))}
            aria-label={`${title} · ${label} 열기`}
          >
            <span className="portal-card-head">
              <span className="portal-head-main">
                <img
                  src={icon}
                  alt=""
                  width={56}
                  height={56}
                  className="portal-app-icon"
                />
                <span className="portal-head-titles">
                  <strong className="portal-head-name">{name}</strong>
                  <span className="portal-head-eyebrow">{eyebrow}</span>
                </span>
              </span>
              <span className="portal-status">{status}</span>
            </span>

            <span className="portal-card-body">
              <span className="flex flex-wrap items-center gap-2">
                <strong className="text-[21px] font-bold tracking-tight text-[#162b46]">{title}</strong>
                <span className="portal-label">{label}</span>
              </span>
              <span className="portal-tags">{tags}</span>
              <span className="mb-6 mt-2.5 flex-1 text-[15px] leading-relaxed text-[#4f6075]">{description}</span>
              <span className="portal-open">
                {guest ? "시작하기" : "바로가기"}
                <ArrowRight size={17} className="portal-open-arrow" />
              </span>
            </span>
          </button>
        ))}
      </div>

      {!activeTenant && (
        <div className="mt-10 flex flex-wrap items-center justify-center gap-x-5 gap-y-2 text-sm text-slate-600">
          <span>서버 없이 내 PC 파일로 바로 쓰고 싶으신가요?</span>
          <a className="portal-link" href="/c/local">
            무료 로컬 모드로 시작하기 <ArrowRight size={16} />
          </a>
          <a className="portal-link" href="/register">
            서버 모드(교회 등록) 안내
          </a>
        </div>
      )}
      <footer className="mt-14 border-t border-slate-200/80 py-7 text-center text-sm text-slate-500">
        하나님나라복음 DNA NETWORK
      </footer>
    </div>
  );
}
