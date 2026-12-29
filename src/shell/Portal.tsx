import { ArrowLeftRight, ArrowRight, Church, LayoutGrid, LogOut } from "lucide-react";
import { useTenant } from "../tenant/TenantContext";
import { ModuleArt } from "./ModuleArt";
import "./portal.css";

export const modules = [
  { id: "office", name: "Office", label: "문서 관리", description: "문서를 작성하고 사역에 필요한 자료를 한곳에서 관리하세요." },
  { id: "erp", name: "ERP", label: "행정·재정", description: "결재할 문서를 확인하고 교회 예산과 지출을 관리하세요." },
  { id: "members", name: "Members", label: "교적 관리", description: "성도와 새가족을 등록하고 공동체별 출석을 확인하세요." },
] as const;

export function Brand() {
  return (
    <span className="inline-flex items-center gap-2 text-[22px] font-bold tracking-tight text-[#193d6d]">
      <span className="block h-9 w-14 overflow-hidden">
        <img src="/hanabok-logo.jpg" alt="" width="56" height="56" />
      </span>
      하나복 OS
    </span>
  );
}

export function PortalHeader() {
  const { activeTenant, activeModule, setActiveModule, signOut, user, access } = useTenant();
  return (
    <header className="portal-header sticky top-0 z-30 border-b border-slate-200 bg-white">
      <div className="mx-auto flex max-w-[1600px] flex-wrap items-center justify-between gap-x-3 px-[4%] py-2">
        <button className="flex min-h-11 items-center" onClick={() => setActiveModule(null)} aria-label="하나복 OS 홈">
          <Brand />
        </button>
        {activeTenant && activeModule && (
          <nav aria-label="업무 앱" className="order-last flex w-full justify-between text-sm font-bold lg:order-none lg:w-auto lg:gap-2">
            <button onClick={() => setActiveModule(null)}><LayoutGrid size={16} />전체 앱</button>
            {modules.map(({ id, name }) => (
              <button key={id} aria-current={id === activeModule ? "page" : undefined} onClick={() => setActiveModule(id)}>{name}</button>
            ))}
          </nav>
        )}
        <div className="flex items-center gap-2 text-sm text-slate-600">
          {!activeTenant ? <>
            <a href="/register">교회 등록</a>
            <a className="portal-primary" href="/login">로그인</a>
          </> : <>
            <span className="hidden items-center gap-2 sm:flex"><Church size={17} />{activeTenant.name}</span>
            {activeTenant.isDemo ? <a href="/welcome">체험 종료</a> : <>
              <a href="/login"><ArrowLeftRight size={15} />교회 전환</a>
              {!user && <a className="portal-primary" href={`/c/${activeTenant.id}/login`}>로그인</a>}
              {user && access?.roles.includes("CHURCH_ADMIN") && <a href={`/c/${activeTenant.id}/settings`}>설정</a>}
            </>}
          </>}
          {user && <button aria-label="로그아웃" onClick={() => void signOut()}><LogOut size={17} /><span className="hidden xl:block">로그아웃</span></button>}
        </div>
      </div>
      {activeTenant && <div className="pb-2 text-center text-xs text-slate-600 sm:hidden">{activeTenant.name}</div>}
    </header>
  );
}

export function PortalHome() {
  const { access, user, activeTenant, setActiveModule } = useTenant();
  const guest = !user && !activeTenant?.isDemo;
  const name = access?.displayName || user?.displayName;
  return (
    <div className="portal-home mx-auto max-w-[1192px] px-5 sm:px-9">
      <h1 className="text-3xl font-bold tracking-tight text-[#152f52] sm:text-4xl">
        {guest ? activeTenant?.name || "교회와 공동체를 위한 하나복 OS" : `안녕하세요${name ? ", " + name + "님" : ""}`}
      </h1>
      <p className="mt-3 text-slate-600">{guest ? "문서 작성부터 교회 행정, 교적 관리까지 한곳에서 시작하세요." : "오늘 사용할 업무 앱을 선택해 주세요."}</p>
      <div className="mt-9 grid gap-6 sm:grid-cols-2 lg:grid-cols-3">
        {modules.map(({ id, name, label, description }) => (
          <button className={`portal-card portal-${id}`} key={id} onClick={() => activeTenant ? setActiveModule(id) : window.location.assign(`/login?module=${id}`)} aria-label={`Hanabok ${name} · ${label} 열기`}>
            <ModuleArt id={id} />
            <span className="flex flex-1 flex-col p-6 xl:p-7">
              <span className="flex flex-wrap items-center gap-3">
                <strong className="text-[28px] tracking-tight text-[#162d4a]">{name}</strong>
                <span className="portal-label">{label}</span>
              </span>
              <span className="mb-7 mt-2 flex-1 text-base leading-relaxed text-slate-600">{description}</span>
              <span className="portal-open">{guest ? "시작하기" : "바로가기"} <ArrowRight size={18} /></span>
            </span>
          </button>
        ))}
      </div>
      {!activeTenant && (
        <div className="mt-9 flex flex-wrap items-center justify-center gap-x-5 text-sm text-slate-600">
          <span>하나복 OS가 처음이신가요?</span>
          <a className="portal-link" href="/c/demo">로그인 없이 체험하기 <ArrowRight size={16}/></a>
          <a className="portal-link" href="/register">교회 등록 안내</a>
        </div>
      )}
      <footer className="mt-14 border-t border-slate-200 py-7 text-center text-sm text-slate-500">하나님나라복음 DNA NETWORK</footer>
    </div>
  );
}
