import { useState, type FormEvent, type ReactNode } from "react";
import { ArrowRight } from "lucide-react";
import { useTenant } from "../tenant/TenantContext";
import { fetchRemoteTenantConfig, getSavedLastChurchId, isValidChurchId, setSavedLastChurchId } from "../tenant/registry";
import { Brand, modules } from "./Portal";
import type { HanabokModuleId } from "../tenant/types";

export function loginPath(id: HanabokModuleId | null) {
  return id ? `/login?module=${id}` : "/login";
}

export function Entry({ children }: { children: ReactNode }) {
  return (
    <main className="portal-home mx-auto max-w-lg px-4 pb-12">
      <a href="/welcome" className="mb-6 flex justify-center"><Brand /></a>
      <section className="space-y-5 rounded-2xl border border-[#e2eaf2] bg-white p-6 text-slate-700 shadow-[0_8px_24px_rgba(21,52,92,0.06)] sm:p-8">
        {children}
      </section>
      <a className="portal-link mt-3 w-full text-sm" href="/welcome">전체 앱으로 돌아가기</a>
    </main>
  );
}

export function Registration() {
  return <Entry>
    <h1 className="text-2xl font-bold text-[#193d6d]">교회 등록 안내</h1>
    <ol className="list-decimal space-y-4 pl-5 leading-relaxed">
      <li>교회 대표자나 담당자가 하나복 운영팀에 교회명과 관리자 연락처를 전달해 개설을 요청해 주세요.</li>
      <li>운영팀과 교회 전용 계정 및 자료 저장 공간을 준비합니다.</li>
      <li>발급받은 교회 코드나 전용 주소로 접속하고, 관리자 승인 후 업무를 시작하세요.</li>
    </ol>
    <a href="/login" className="portal-primary w-full">이미 등록된 교회로 로그인</a>
    <a href="/c/local" className="portal-link w-full">무료 로컬 모드로 바로 시작하기</a>
  </Entry>;
}

export function ChurchLogin() {
  const { tenants, activeModule, selectedChurchId, user, memberships, selectChurch } = useTenant();
  const app = modules.find(m => m.id === activeModule);
  const saved = getSavedLastChurchId();
  const [query, setQuery] = useState(selectedChurchId || saved || "");
  const [remember, setRemember] = useState(!!saved);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState(selectedChurchId ? "교회를 찾지 못했습니다. 교회 코드를 확인해 주세요." : "");

  async function submit(event: FormEvent) {
    event.preventDefault();
    const value = query.trim().toLowerCase();
    const matches = tenants.filter(t => !t.isDemo && (t.id === value || t.name.toLowerCase() === value));
    if (matches.length > 1) return setError("같은 이름의 교회가 있습니다. 교회 코드를 입력해 주세요.");
    setBusy(true);
    setError("");
    try {
      let id = matches[0]?.id;
      if (!id && value.length >= 2) {
        const response = await fetch(`/api/church-lookup?name=${encodeURIComponent(value)}`, { signal: AbortSignal.timeout(8000) });
        if (response.status === 409) return setError("같은 이름의 교회가 있습니다. 교회 코드를 입력해 주세요.");
        if (response.headers.get("content-type")?.includes("application/json") && response.ok) {
          id = (await response.json()).id;
        }
        if (!id && isValidChurchId(value) && value !== "demo" && await fetchRemoteTenantConfig(value)) id = value;
      }
      if (!isValidChurchId(id) || id === "demo") return setError("교회 이름 전체 또는 발급받은 교회 코드를 확인해 주세요.");
      setSavedLastChurchId(remember ? id : null);
      window.location.assign(`/c/${id}/${activeModule || "login"}`);
    } catch {
      setError("교회 정보를 조회할 수 없습니다. 잠시 후 다시 시도해 주세요.");
    } finally {
      setBusy(false);
    }
  }

  return <Entry>
    <div className="flex items-center gap-3.5">
      {app && (
        <img
          src={app.icon}
          alt=""
          width={48}
          height={48}
          className="h-12 w-12 shrink-0 rounded-xl object-cover shadow-sm ring-1 ring-slate-200/80"
        />
      )}
      <div>
        <h1 className="text-2xl font-bold text-[#153663]">{app ? `${app.title} 시작하기` : "하나복 OS 로그인"}</h1>
        <p className="mt-0.5 text-sm text-slate-600">소속 교회를 확인한 후 교회 계정으로 로그인하세요.</p>
      </div>
    </div>
    {user && memberships.length > 0 && (
      <div className="space-y-2 rounded-xl border border-teal-200 bg-teal-50/60 p-3.5">
        <p className="text-xs font-bold text-teal-900">내 소속 교회 ({memberships.length})</p>
        <div className="grid gap-2">
          {memberships.map((m) => (
            <button
              key={m.churchId}
              type="button"
              onClick={() => selectChurch(m.churchId)}
              className="flex items-center justify-between rounded-lg bg-white px-3 py-2 text-left text-sm font-semibold text-slate-900 shadow-sm ring-1 ring-teal-200 hover:bg-teal-50"
            >
              <span>{m.churchName}</span>
              <span className="text-xs font-normal text-teal-700">/c/{m.churchId} →</span>
            </button>
          ))}
        </div>
      </div>
    )}
    <form className="space-y-4" onSubmit={submit}>
      <label className="block font-bold">교회명 또는 교회 코드
        <input required maxLength={100} value={query} onChange={e => setQuery(e.target.value)}
          className="mt-2 block w-full rounded-xl border border-slate-300 p-3 font-normal"
          placeholder="교회 이름 전체 또는 코드 입력" />
      </label>
      <label className="flex min-h-11 items-center gap-2 text-sm">
        <input type="checkbox" checked={remember} onChange={e => setRemember(e.target.checked)} />
        이 기기에서 소속 교회 기억하기
      </label>
      {error && <p role="alert" className="text-sm text-rose-700">{error}</p>}
      <button className="portal-primary w-full" disabled={busy}>{busy ? "확인 중…" : "계속하기"} <ArrowRight size={16}/></button>
    </form>
    <div className="flex flex-wrap justify-between gap-2 border-t border-slate-200 pt-3 text-sm">
      <a className="portal-link" href={`/c/local${activeModule ? "/" + activeModule : ""}`}>무료 로컬 모드로 시작하기 (PC 파일 저장)</a>
      <a className="portal-link" href="/register">교회 등록 안내</a>
    </div>
    <p className="text-xs text-slate-500">로컬 모드는 서버 없이 무료로 사용하며, Office는 문서 파일(`.docx`/`.xlsx`/`.pptx`/`.hwpx`)로, 전자결재·ERP·Members는 암호화 파일(<code>.hanabok</code>)로 내 PC에 안전하게 저장합니다.</p>
  </Entry>;
}
