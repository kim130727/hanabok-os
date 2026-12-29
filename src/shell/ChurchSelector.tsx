import { useState, type FormEvent } from "react";
import { Building2, Database, ExternalLink, HardDrive, Plus, ShieldCheck, Trash2 } from "lucide-react";
import { useTenant } from "../tenant/TenantContext";
import { isValidChurchId } from "../tenant/registry";
import type { ChurchTenantConfig, StorageProviderKind } from "../tenant/types";

export function ChurchSelector() {
  const { activeTenant, tenants, selectChurch, upsertCustomTenant, deleteCustomTenant } = useTenant();
  const [showAddForm, setShowAddForm] = useState(false);

  const [churchId, setChurchId] = useState("");
  const [name, setName] = useState("");
  const [subtitle, setSubtitle] = useState("");
  const [homepageUrl, setHomepageUrl] = useState("");
  const [storageProvider, setStorageProvider] = useState<StorageProviderKind>("b2");
  const [apiKey, setApiKey] = useState("");
  const [authDomain, setAuthDomain] = useState("");
  const [projectId, setProjectId] = useState("");
  const [appId, setAppId] = useState("");
  const [formError, setFormError] = useState("");

  function handleCreateTenant(e: FormEvent) {
    e.preventDefault();
    const normalizedId = churchId.trim().toLowerCase();
    if (!isValidChurchId(normalizedId)) {
      setFormError("교회 ID는 영문 소문자·숫자·하이픈 2~48자로 입력해 주세요 (예: grace-church).");
      return;
    }
    if (tenants.some(t => t.id === normalizedId)) {
      setFormError("이미 사용 중인 교회 코드입니다.");
      return;
    }
    if (!name.trim()) {
      setFormError("교회 이름을 입력해 주세요.");
      return;
    }

    const hasFirebase = apiKey.trim() && authDomain.trim() && projectId.trim() && appId.trim();
    if (!hasFirebase) {
      setFormError("교회 전용 Firebase 웹 설정을 모두 입력해 주세요.");
      return;
    }
    const nextTenant: ChurchTenantConfig = {
      id: normalizedId,
      name: name.trim(),
      subtitle: subtitle.trim() || "독립 저장소 연결 교회",
      homepageUrl: homepageUrl.trim() || undefined,
      accentColor: "#0f766e",
      storageProvider,
      firestoreLayout: "root",
      firebase: hasFirebase
        ? {
            apiKey: apiKey.trim(),
            authDomain: authDomain.trim(),
            projectId: projectId.trim(),
            appId: appId.trim(),
          }
        : null,
    };

    upsertCustomTenant(nextTenant);
    setFormError("");
    setShowAddForm(false);
    selectChurch(normalizedId);
  }

  return (
    <div className="min-h-screen bg-slate-50 px-4 py-12">
      <div className="mx-auto max-w-4xl">
        <header className="mb-10 text-center">
          <div className="mb-3 inline-flex items-center gap-2 rounded-full bg-teal-50 px-3.5 py-1 text-xs font-semibold text-teal-700 ring-1 ring-teal-200">
            <ShieldCheck className="h-3.5 w-3.5" />
            하나복 OS v2.0 · 멀티테넌트 공용 웹앱
          </div>
          <h1 className="text-3xl font-bold tracking-tight text-slate-900">
            교회 연결 관리
          </h1>
          <p className="mt-2 text-sm text-slate-600">
            이 브라우저에 저장한 연결 정보만 관리합니다. 교회 개설과 서버 설정은 운영팀에 요청해 주세요.
          </p>
        </header>

        <div className="grid gap-4 sm:grid-cols-2">
          {tenants.filter(t => t.id === activeTenant?.id).map((t) => {
            const isBuiltin = t.id === "saenuree3" || t.id === "demo";
            return (
              <div
                key={t.id}
                className="group relative flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-6 shadow-sm transition hover:border-teal-400 hover:shadow-md"
              >
                <div>
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-center gap-3">
                      <div
                        className="flex h-11 w-11 items-center justify-center rounded-xl text-white"
                        style={{ backgroundColor: t.accentColor ?? "#0f766e" }}
                      >
                        <Building2 className="h-5 w-5" />
                      </div>
                      <div>
                        <h2 className="text-lg font-bold text-slate-900">{t.name}</h2>
                        <p className="text-xs text-slate-500">{t.subtitle ?? `/c/${t.id}`}</p>
                      </div>
                    </div>
                    {!isBuiltin && (
                      <button
                        type="button"
                        onClick={() => deleteCustomTenant(t.id)}
                        className="rounded-lg p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                        title="로컬 등록 삭제"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    )}
                  </div>

                  <div className="mt-4 flex flex-wrap gap-2 text-xs">
                    <span className="inline-flex items-center gap-1 rounded-md bg-slate-100 px-2.5 py-1 font-medium text-slate-700">
                      <Database className="h-3.5 w-3.5 text-teal-600" />
                      {t.firebase ? `Firebase: ${t.firebase.projectId}` : t.isDemo ? "체험 샌드박스" : "Firebase 설정 대기"}
                    </span>
                    <span className="inline-flex items-center gap-1 rounded-md bg-slate-100 px-2.5 py-1 font-medium text-slate-700">
                      <HardDrive className="h-3.5 w-3.5 text-indigo-600" />
                      Storage: {t.storageProvider.toUpperCase()}
                    </span>
                  </div>
                </div>

                <div className="mt-6 flex items-center justify-between gap-2 border-t border-slate-100 pt-4">
                  <button
                    type="button"
                    onClick={() => selectChurch(t.id)}
                    className="flex-1 rounded-xl bg-slate-900 px-4 py-2.5 text-sm font-semibold text-white transition hover:bg-teal-700"
                  >
                    업무 포털 열기
                  </button>
                  {t.homepageUrl && (
                    <a
                      href={t.homepageUrl}
                      target="_blank"
                      rel="noreferrer"
                      className="inline-flex items-center gap-1 rounded-xl border border-slate-200 px-3 py-2.5 text-xs font-medium text-slate-600 hover:bg-slate-50"
                    >
                      홈페이지
                      <ExternalLink className="h-3.5 w-3.5" />
                    </a>
                  )}
                </div>
              </div>
            );
          })}
        </div>

        <div className="mt-8 rounded-2xl border border-dashed border-slate-300 bg-white p-6">
          {!showAddForm ? (
            <div className="flex flex-col items-center justify-between gap-4 sm:flex-row">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  새 교회 독립 저장소 연결
                </h3>
                <p className="text-xs text-slate-500">
                  자체 Firebase 프로젝트와 Backblaze B2 또는 Cloudflare R2 버킷을 연결해 바로 시작할 수 있습니다.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowAddForm(true)}
                className="inline-flex items-center gap-2 rounded-xl bg-teal-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-teal-700"
              >
                <Plus className="h-4 w-4" />
                교회 연결 추가
              </button>
            </div>
          ) : (
            <form onSubmit={handleCreateTenant} className="space-y-4">
              <div className="flex items-center justify-between">
                <h3 className="text-base font-semibold text-slate-900">새 교회 독립 저장소 등록</h3>
                <button
                  type="button"
                  onClick={() => setShowAddForm(false)}
                  className="text-xs font-medium text-slate-500 hover:text-slate-800"
                >
                  닫기
                </button>
              </div>

              {formError && (
                <p className="rounded-lg bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
                  {formError}
                </p>
              )}

              <div className="grid gap-3 sm:grid-cols-2">
                <label className="block text-xs font-medium text-slate-700">
                  교회 식별 ID (영문 소문자)
                  <input
                    value={churchId}
                    onChange={(e) => setChurchId(e.target.value)}
                    placeholder="예: saenuree3"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  교회 이름
                  <input
                    value={name}
                    onChange={(e) => setName(e.target.value)}
                    placeholder="예: 은혜교회"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  지역 / 설명 (선택)
                  <input
                    value={subtitle}
                    onChange={(e) => setSubtitle(e.target.value)}
                    placeholder="예: 경기 성남"
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  />
                </label>
                <label className="block text-xs font-medium text-slate-700">
                  비공개 파일 저장소 (Storage)
                  <select
                    value={storageProvider}
                    onChange={(e) => setStorageProvider(e.target.value as StorageProviderKind)}
                    className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-sm"
                  >
                    <option value="b2">Backblaze B2 (S3 호환)</option>
                    <option value="r2">Cloudflare R2 (S3 호환)</option>

                  </select>
                </label>
              </div>

              <div className="rounded-xl bg-slate-50 p-4">
                <p className="mb-3 text-xs font-semibold text-slate-700">
                  교회 전용 Firebase 웹 설정 (필수)
                </p>
                <div className="grid gap-3 sm:grid-cols-2">
                  <input
                    value={projectId}
                    onChange={(e) => setProjectId(e.target.value)}
                    placeholder="projectId (예: my-church-db)"
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs"
                  />
                  <input
                    value={authDomain}
                    onChange={(e) => setAuthDomain(e.target.value)}
                    placeholder="authDomain (예: my-church-db.firebaseapp.com)"
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs"
                  />
                  <input
                    value={apiKey}
                    onChange={(e) => setApiKey(e.target.value)}
                    placeholder="apiKey"
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs"
                  />
                  <input
                    value={appId}
                    onChange={(e) => setAppId(e.target.value)}
                    placeholder="appId"
                    className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setShowAddForm(false)}
                  className="rounded-xl border border-slate-200 px-4 py-2 text-sm font-medium text-slate-600"
                >
                  취소
                </button>
                <button
                  type="submit"
                  className="rounded-xl bg-teal-600 px-5 py-2 text-sm font-semibold text-white hover:bg-teal-700"
                >
                  저장하고 연결하기
                </button>
              </div>
            </form>
          )}
        </div>
      </div>
    </div>
  );
}
