import { useEffect, useRef, useState } from "react";
import { OfficeSession, preview, copy, type Template } from "./officeSession";
import type { Result } from "./contract";

type Props = {
  session: OfficeSession;
  activeId: string;
  select: (id: string) => void;
  viewKey: string;
};

// The host changes viewKey on principal, document, tab or template revision changes.
export function OfficeReview(props: Props) {
  const { session, activeId, viewKey } = props;
  const forms = session.templates();
  const form = forms.find((t) => t.id === activeId);
  if (!form) return null;
  return (
    <Fields
      key={JSON.stringify([viewKey, activeId, form.version])}
      {...props}
      form={form}
      forms={forms}
    />
  );
}
function Fields({
  session,
  select,
  form,
  forms,
}: { form: Template; forms: Template[] } & Props) {
  const [data, setData] = useState<Record<string, string>>({});
  const [title, setTitle] = useState(form.templateName + " 사본");
  const [id, setId] = useState("");
  const [size, setSize] = useState(0);
  const [error, setError] = useState({ key: "", message: "" });
  const [busy, setBusy] = useState(false);
  const lock = useRef(false),
    mounted = useRef(true);
  const report = session.report(id);
  const editable = session.executor
    .list(session.executor.context())
    .some((t) => t.name === copy);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      session.clear();
    };
  }, [session]);
  useEffect(() => {
    if (!id) return;
    const timer = setInterval(() => {
      if (!session.report(id)) {
        setId("");
        setSize(0);
        setError({ key: "", message: "검토가 만료됐습니다. 다시 검토하세요." });
      }
    }, 1000);
    return () => clearInterval(timer);
  }, [id, session]);
  function changed() {
    session.clear();
    setId("");
    setSize(0);
    setError({
      key: "",
      message: id ? "입력값이 바뀌었습니다. 다시 검토하세요." : "",
    });
  }
  async function action(build: boolean) {
    if (lock.current) return;
    lock.current = true;
    setBusy(true);
    try {
      const fields = Object.entries(data)
        .filter(([, v]) => v.trim())
        .map(([key, value]) => ({ key, value }));
      if (!build) {
        changed();
        const missing = form.schemaJson.required?.find(
          (k) =>
            !data[k]?.trim() &&
            form.schemaJson.properties[k].default === undefined,
        );
        if (missing || !fields.length) {
          const key = missing ?? Object.keys(form.schemaJson.properties)[0];
          setError({
            key,
            message:
              (form.schemaJson.properties[key].title ?? key) +
              " 항목을 입력하세요.",
          });
          return;
        }
      }
      const r: Result = build
        ? await session.submit(copy, { title, previewId: id })
        : await session.submit(preview, {
            templateId: form.id,
            templateVersion: form.version,
            fields,
          });
      if (!mounted.current) return;
      if (r.status !== "succeeded") {
        setId("");
        setSize(0);
        setError(
          session.problem() ?? {
            key: "",
            message:
              r.status === "failed" && r.error === "FORBIDDEN"
                ? "접근 권한을 확인하세요."
                : "양식과 입력값을 다시 검토하세요.",
          },
        );
        return;
      }
      setError({ key: "", message: "" });
      if (build) setSize(Number(r.output.byteLength));
      else setId(String(r.output.previewId));
    } catch {
      if (mounted.current)
        setError({ key: "", message: "입력 형식을 확인하고 다시 검토하세요." });
    } finally {
      lock.current = false;
      if (mounted.current) setBusy(false);
    }
  }
  const input =
    "mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-3 py-2";
  return (
    <section
      className="mx-auto max-w-2xl rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-800 shadow-sm"
      aria-label="DOCX 양식 검토"
    >
      <h2 className="text-lg font-semibold">DOCX 양식 검토</h2>
      <p className="my-2 text-slate-600">
        원본을 변경하거나 저장하지 않습니다. 사본은 현재 탭에만 임시 보관됩니다.
      </p>
      <fieldset disabled={busy} className="min-w-0 space-y-3">
        <label className="block">
          양식 선택
          <select
            className={input}
            value={form.id}
            onChange={(e) => {
              changed();
              select(e.target.value);
            }}
          >
            {forms.map((t) => (
              <option key={t.id} value={t.id}>
                {t.templateName}
              </option>
            ))}
          </select>
        </label>
        <label className="block">
          문서 제목
          <input
            className={input}
            maxLength={120}
            value={title}
            onChange={(e) => {
              changed();
              setTitle(e.target.value);
            }}
          />
        </label>
        {Object.entries(form.schemaJson.properties).map(([key, spec]) => {
          const required = form.schemaJson.required?.includes(key);
          const attrs = {
            className: input,
            maxLength: 120,
            "aria-invalid": error.key === key,
            "aria-required": !!required,
            value: data[key] ?? "",
            onChange: (
              e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement>,
            ) => {
              changed();
              setData({ ...data, [key]: e.target.value });
            },
            placeholder:
              spec.default !== undefined
                ? "기본값 · " + spec.default
                : spec.format === "date"
                  ? "YYYY-MM-DD"
                  : "",
          };
          return (
            <label className="block" key={key}>
              {spec.title ?? key}
              {required ? " (필수)" : ""}
              {spec["x-widget"] === "textarea" ? (
                <textarea {...attrs} />
              ) : (
                <input {...attrs} />
              )}
            </label>
          );
        })}
        <button
          className="rounded-md border border-blue-700 px-3 py-2 text-blue-800"
          type="button"
          onClick={() => action(false)}
        >
          필드 검토
        </button>
      </fieldset>
      {error.message && (
        <p className="my-2 text-red-700" role="alert">
          {error.message}
        </p>
      )}
      {report && (
        <div className="mt-4 rounded-lg bg-slate-50 p-3">
          <h3 className="font-semibold break-all">{title}</h3>
          {report.map((row) => (
            <p key={row.key} className="my-2 whitespace-pre-wrap break-all">
              {row.label} ·{" "}
              {row.source === "input"
                ? "입력값"
                : row.source === "default"
                  ? "기본값"
                  : "비어 있음"}{" "}
              · {row.formattedValue}
            </p>
          ))}
          {editable && (
            <button
              className="rounded-md bg-blue-800 px-3 py-2 text-white disabled:opacity-50"
              type="button"
              disabled={busy || !!size || !title.trim()}
              onClick={() => action(true)}
            >
              DOCX 사본 생성
            </button>
          )}
          {size > 0 && editable && (
            <p role="status" className="mt-3 text-emerald-800">
              재개봉 및 값 대조 완료 · {size} 바이트 · 미저장
            </p>
          )}
        </div>
      )}
    </section>
  );
}
