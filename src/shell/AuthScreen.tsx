import { useState, type FormEvent } from "react";
import { ArrowLeft, Building2, Lock, Mail } from "lucide-react";
import { sendPasswordResetEmail } from "firebase/auth";
import { Entry, loginPath } from "./Entry";
import { modules } from "./Portal";
import { useTenant } from "../tenant/TenantContext";

export function AuthScreen() {
  const { activeTenant, signIn, signUp, firebase, activeModule } = useTenant();
  const [mode, setMode] = useState<"login" | "signup">("login");
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [notice, setNotice] = useState("");
  const [error, setError] = useState("");
  const [submitting, setSubmitting] = useState(false);

  if (!activeTenant) return null;

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setNotice("");
    setError("");
    setSubmitting(true);
    try {
      if (mode === "login") {
        await signIn(email.trim(), password);
      } else {
        await signUp(email.trim(), password);
      }
    } catch {
      setError(mode === "login" ? "로그인할 수 없습니다. 소속 교회와 이메일, 비밀번호를 확인해 주세요." : "계정을 만들 수 없습니다. 이메일과 비밀번호를 확인해 주세요.");
    } finally {
      setSubmitting(false);
    }
  }

  return (
    <Entry>
        <a href={loginPath(activeModule)} className="portal-link text-sm">
          <ArrowLeft className="h-3.5 w-3.5" />
          다른 교회 선택
        </a>

        <div className="mb-6 flex items-center gap-3.5">
          {modules.find(m => m.id === activeModule) ? (
            <img
              src={modules.find(m => m.id === activeModule)!.icon}
              alt=""
              width={44}
              height={44}
              className="h-11 w-11 shrink-0 rounded-xl object-cover shadow-sm ring-1 ring-slate-200/80"
            />
          ) : (
            <div
              className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl text-white"
              style={{ backgroundColor: activeTenant.accentColor ?? "#1d4e9e" }}
            >
              <Building2 className="h-5 w-5" />
            </div>
          )}
          <div>
            <h1 className="text-xl font-bold text-[#153663]">{activeTenant.name}</h1>
            <p className="text-xs text-slate-500">
              {modules.find(m => m.id === activeModule)?.title || "하나복 OS"} · {mode === "login" ? "로그인" : "회원가입"}
            </p>
          </div>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          {error && (
            <div className="rounded-xl bg-rose-50 px-3.5 py-2.5 text-xs font-medium text-rose-700">
              {error}
            </div>
          )}

          <label className="block text-xs font-medium text-slate-700">
            이메일
            <div className="relative mt-1">
              <Mail className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="name@church.org"
                className="w-full rounded-xl border border-slate-300 py-2 pl-9 pr-3 text-sm focus:border-teal-500 focus:outline-none"
              />
            </div>
          </label>

          <label className="block text-xs font-medium text-slate-700">
            비밀번호
            <div className="relative mt-1">
              <Lock className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="password"
                required
                minLength={6}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="6자 이상"
                className="w-full rounded-xl border border-slate-300 py-2 pl-9 pr-3 text-sm focus:border-teal-500 focus:outline-none"
              />
            </div>
          </label>

          <button
            type="submit"
            disabled={submitting}
            className="portal-primary w-full py-2.5 text-sm"
          >
            {submitting ? "처리 중..." : mode === "login" ? "로그인" : "회원가입"}
          </button>
        </form>

        <div className="mt-5 text-center text-xs text-slate-500">
          {mode === "login" ? (
            <>
              계정이 없으신가요?{" "}
              <button
                type="button"
                onClick={() => setMode("signup")}
                className="font-semibold text-teal-700 hover:underline"
              >
                회원가입
              </button>
            </>
          ) : (
            <>
              이미 계정이 있으신가요?{" "}
              <button
                type="button"
                onClick={() => setMode("login")}
                className="font-semibold text-teal-700 hover:underline"
              >
                로그인
              </button>
            </>
          )}
        </div>
        {mode === "login" && <button className="portal-link w-full text-sm" disabled={submitting} onClick={async () => {
          setNotice("");
          setError("");
          if (!firebase || !email.trim()) return setError("비밀번호를 재설정할 이메일을 입력해 주세요.");
          setSubmitting(true);
          try {
            await sendPasswordResetEmail(firebase.auth, email.trim());
            setNotice("등록된 이메일로 전송된 비밀번호 재설정 안내를 확인해 주세요.");
          } catch {
            setError("재설정 안내를 보낼 수 없습니다. 이메일을 확인해 주세요.");
          } finally {
            setSubmitting(false);
          }
        }}>비밀번호 찾기</button>}
        {notice && <p role="status" className="text-sm">{notice}</p>}
    </Entry>
  );
}
