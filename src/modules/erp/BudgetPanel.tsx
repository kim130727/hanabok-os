import { useEffect, useState } from "react";
import type { RequestApi } from "./workspace";
import { button, input, primary } from "./eapproval/common";
import {
  change,
  fields,
  headings,
  report,
  sum,
  type PlanList,
  type PlanLine,
  type Plan,
  type Preview,
} from "./budgetPlan";

type Props = { api: RequestApi; refresh: (versionId: number) => Promise<void> };
const format = (v: number | null) => (v === null ? "미입력" : v.toLocaleString("ko-KR"));
const errorText = (err: unknown) => (err instanceof Error ? err.message : "요청을 처리하지 못했습니다.");
function Totals({ lines, year }: { lines: PlanLine[]; year: number }) {
  const labels = headings(year);
  const income = sum(lines.filter((l) => l.direction === "INCOME"));
  const expense = sum(lines.filter((l) => l.direction === "EXPENSE"));
  return (
    <table className="w-full text-right">
      <thead>
        <tr>
          <th>구분 (원)</th>
          {fields.map((f) => (
            <th key={f}>{labels[f]}</th>
          ))}
        </tr>
      </thead>
      <tbody>
        {["수입", "지출", "수지 차액"].map((title, i) => (
          <tr key={title}>
            <th>{title}</th>
            {fields.map((f) => (
              <td key={f}>
                {format(i === 0 ? income[f] : i === 1 ? expense[f] : income[f] - expense[f])}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

export default function BudgetPanel(props: Props) {
  const [year, setYear] = useState(new Date().getFullYear());
  return (
    <div className="min-w-0 space-y-3 p-3 text-sm">
      <label>
        편성 연도{" "}
        <select className={input} value={year} onChange={(e) => setYear(+e.target.value)}>
          {Array.from({ length: 101 }, (_, i) => (
            <option key={i}>{2000 + i}</option>
          ))}
        </select>
      </label>
      <Period key={year} year={year} {...props} />
    </div>
  );
}
function Period({ api, year, refresh }: Props & { year: number }) {
  const [data, set] = useState<PlanList>();
  const [previous, prior] = useState<Plan>();
  const [preview, stage] = useState<Preview>();
  const [selected, select] = useState("");
  const [busy, lock] = useState(false);
  const [config, configure] = useState("");
  const [error, fail] = useState("");
  const [editing, edit] = useState<PlanLine>();
  const path = (action: string, y = year) => "/api/v1/erp/planning/" + action + "?year=" + y;
  const post = <T,>(action: string, body: object) =>
    api<T>(path(action), {
      method: "POST",
      body: body instanceof FormData ? body : JSON.stringify(body),
    });
  const list = () => api<PlanList>(path("list"));
  useEffect(() => {
    let active = true;
    list()
      .then((value) => {
        if (!active) return;
        set(value);
        stage(value.pending);
        configure(JSON.stringify(value.template, null, 2));
        select(value.plans.at(-1)?.id ?? "");
      })
      .catch((e) => {
        if (active) fail(errorText(e));
      });
    if (year > 2000)
      api<PlanList>(path("list", year - 1))
        .then((result) => {
          if (active) prior(result.plans.filter((p) => p.status === "CONFIRMED").at(-1));
        })
        .catch(() => {
          if (active) prior(undefined);
        });
    return () => {
      active = false;
    };
  }, [api, year]);
  async function run(fn: () => Promise<void>) {
    if (busy) return;
    lock(true);
    fail("");
    try {
      await fn();
    } catch (e) {
      fail(errorText(e));
    } finally {
      lock(false);
    }
  }
  const [comparison, compare] = useState<string[]>([]);
  const [basis, setBasis] = useState("");
  const plan = data?.plans.find((p) => p.id === selected);
  const lines = preview?.lines ?? plan?.lines ?? [];
  const labels = headings(year);
  function write(action: string, source?: Plan, extra: object = {}) {
    void run(async () => {
      const saved = await post<Plan>(action, { id: source?.id, revision: source?.revision, ...extra });
      if (!saved?.id) throw Error("저장 결과를 확인하세요.");
      const fresh = await list();
      set(fresh);
      select(saved.id);
      stage(undefined);
      edit(undefined);
      if (saved.versionId) await refresh(saved.versionId);
    });
  }
  return (
    <>
      {error && (
        <p role="alert" className="text-rose-700">
          {error}
        </p>
      )}
      {data && (
        <fieldset disabled={busy} className="min-w-0 space-y-3">
          <p>
            {data.church} · {data.template.name} · {data.template.ledger} · {data.template.fund}
          </p>
          {data.rights.edit && (
            <>
              <details>
                <summary className="cursor-pointer">교회별 설정 · 열과 집계 행 매핑</summary>
                <p>시트별 열 문자와 집계 행을 지정합니다. 비목 연결 키는 시트명!행 번호입니다.</p>
                <pre className="overflow-auto text-xs">
                  {
                    '예) "sheets": {"관리":{"header":2,"item":"B","columns":{"budget":"F"},"totals":{"10":"합계"}}}\n"links": {"관리!3":{"department":"시설팀","account":"임차료","report":"월세관리비"}}'
                  }
                </pre>
                <textarea
                  className={input}
                  rows={10}
                  aria-label="교회별 예산 설정"
                  value={config}
                  onChange={(e) => configure(e.target.value)}
                />
                <button
                  className={button}
                  onClick={() =>
                    void run(async () => {
                      await post("template", {
                        revision: data.templateRevision,
                        template: JSON.parse(config),
                      });
                      set(await list());
                      stage(undefined);
                    })
                  }
                >
                  설정 저장
                </button>
              </details>
              <label>
                다년도 XLSX 선택{" "}
                <input
                  disabled={!!data.plans.length || !!(preview && !preview.errors.length)}
                  type="file"
                  accept=".xlsx"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    e.target.value = "";
                    if (!file) return;
                    void run(async () => {
                      stage(undefined);
                      edit(undefined);
                      const form = new FormData();
                      form.set("file", file);
                      stage(await post<Preview>("preview", form));
                    });
                  }}
                />
              </label>
              {previous && !preview && !data.plans.length && (
                <button className={button} onClick={() => write("copy", previous)}>
                  전년도 확정본 복사
                </button>
              )}
            </>
          )}
          {data.plans.length > 0 && (
            <label>
              예산 버전
              <select
                className={input}
                value={selected}
                onChange={(e) => {
                  stage(undefined);
                  edit(undefined);
                  select(e.target.value);
                }}
              >
                {data.plans.map((p, i) => (
                  <option key={p.id} value={p.id}>
                    {i + 1} · {p.kind === "BASE" ? "본예산" : "추경"} ·{" "}
                    {p.status === "DRAFT" ? "초안" : "확정"}
                  </option>
                ))}
              </select>
            </label>
          )}
          {preview && (
            <>
              <p>
                {preview.filename} · {preview.sheets.length}시트 · 상세 {lines.length}행 · 대조{" "}
                {preview.checks.length}건
              </p>
              <details>
                <summary>원본 정보와 대조 결과</summary>
                {preview.sheets.map((s) => (
                  <p key={s.name}>
                    {s.name} · {s.title} · {s.years.join(" / ")} · {s.unit} · 헤더 {s.header}행 · 병합{" "}
                    {s.merges.join(", ")} · 수식 행 {s.formulas.join(", ")}
                  </p>
                ))}
                <div className="overflow-auto">
                  <table className="w-full text-right whitespace-nowrap">
                    <thead>
                      <tr>
                        <th>집계 출처</th>
                        {fields.map((f) => (
                          <th key={f}>{labels[f]} 원본 / 재계산 / 차이</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {preview.checks.map((c) => (
                        <tr key={c.sheet + "!" + c.row}>
                          <th>
                            {c.sheet}!{c.row} {c.label}
                          </th>
                          {fields.map((f) => (
                            <td key={f} className={c.difference[f] !== 0 ? "text-rose-700" : ""}>
                              {format(c.original[f])} / {format(c.calculated[f])} /{" "}
                              {format(c.difference[f])}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </details>
              {preview.errors.map((e, i) => (
                <p key={i} className="text-rose-700">
                  {e}
                </p>
              ))}
              <button
                className={button}
                onClick={() =>
                  void run(async () => {
                    if (!preview.errors.length) await post("cancel", { digest: preview.digest });
                    stage(undefined);
                  })
                }
              >
                미리보기 취소
              </button>
              <button
                className={primary}
                disabled={!!preview.errors.length || !!data.plans.length}
                onClick={() => write("save", undefined, { digest: preview.digest })}
              >
                검증한 초안 저장
              </button>
            </>
          )}
          {!preview && plan && (
            <>
              <p>
                {plan.kind === "BASE" ? "본예산" : "추경"}{" "}
                {plan.status === "CONFIRMED" ? "확정" : "초안"} · 변경 번호 {plan.revision} ·{" "}
                {plan.source.filename} · {plan.template.ledger} · {plan.template.fund}
              </p>
              <details>
                <summary>변경 이력과 출처</summary>
                <p className="break-all">
                  {plan.source.year}년 · {plan.source.digest} · {plan.parent}
                </p>
                {plan.events.map((ev, i) => (
                  <p key={i}>
                    {ev.at} · 담당 #{ev.actor} · {ev.reason}{" "}
                    {ev.changes
                      .map((c) => c.key + " " + format(c.before.budget) + " → " + format(c.after.budget))
                      .join(", ")}
                  </p>
                ))}
              </details>
              {data.rights.edit && (
                <details>
                  <summary>변경 XLSX 행별 비교</summary>
                  <input
                    type="file"
                    accept=".xlsx"
                    aria-label="변경 XLSX"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      e.target.value = "";
                      if (!f) return;
                      void run(async () => {
                        const body = new FormData();
                        body.set("file", f);
                        body.set("plan", plan.id);
                        const diff = await post<{
                          errors: string[];
                          changes: { key: string; before?: PlanLine; after?: PlanLine }[];
                        }>("compare", body);
                        compare([
                          ...diff.errors,
                          ...diff.changes.map(
                            (c) =>
                              c.key +
                              " " +
                              (c.before?.item ?? "추가") +
                              " " +
                              (c.before?.budget ?? "—") +
                              " → " +
                              (c.after?.item ?? "삭제") +
                              " " +
                              (c.after?.budget ?? "—"),
                          ),
                        ]);
                      });
                    }}
                  />
                  {comparison.map((t, i) => (
                    <p key={i}>{t}</p>
                  ))}
                </details>
              )}
              {plan.status === "DRAFT" && (
                <details>
                  <summary>부서 제출 · 심의 · 전용 · 조직 변경 {plan.review?.status}</summary>
                  <label>
                    처리 근거
                    <input className={input} value={basis} onChange={(e) => setBasis(e.target.value)} />
                  </label>
                  {data.rights.edit && (
                    <>
                      <form
                        onSubmit={(e) => {
                          e.preventDefault();
                          write("submit", plan, {
                            unit: new FormData(e.currentTarget).get("unit"),
                            reason: basis,
                          });
                        }}
                      >
                        <select className={input} name="unit" aria-label="제출 조직">
                          {[...new Set(plan.lines.flatMap((l) => [l.organization, l.department]))].map(
                            (n) => (
                              <option key={n}>{n}</option>
                            ),
                          )}
                        </select>
                        <button className={button}>예산안 제출</button>
                      </form>
                      {plan.kind === "SUPPLEMENT" && (
                        <form
                          onSubmit={(e) => {
                            e.preventDefault();
                            const f = new FormData(e.currentTarget);
                            write("transfer", plan, {
                              from: f.get("from"),
                              to: f.get("to"),
                              amount: Number(f.get("amount")),
                              reason: basis,
                            });
                          }}
                        >
                          {["from", "to"].map((name, i) => (
                            <label key={name}>
                              {i ? "도착 비목" : "출발 비목"}
                              <select className={input} name={name}>
                                {plan.lines
                                  .filter((l) => l.direction === "EXPENSE")
                                  .map((l) => (
                                    <option key={l.key} value={l.key}>
                                      {l.key} {l.item}
                                    </option>
                                  ))}
                              </select>
                            </label>
                          ))}
                          <input
                            type="number"
                            min="1"
                            name="amount"
                            aria-label="전용액"
                            className={input}
                            required
                          />
                          <button className={button}>전용 초안 반영</button>
                        </form>
                      )}
                      <form
                        onSubmit={(e) => {
                          e.preventDefault();
                          const f = new FormData(e.currentTarget);
                          write("organize", plan, {
                            date: f.get("date"),
                            key: f.get("key"),
                            unit: Number(f.get("unit")),
                            reason: basis,
                          });
                        }}
                      >
                        <select className={input} name="key" aria-label="조직 변경 비목">
                          {plan.lines.map((l) => (
                            <option key={l.key} value={l.key}>
                              {l.key} {l.item}
                            </option>
                          ))}
                        </select>
                        <select className={input} name="unit" aria-label="변경 부서">
                          <option value="1">교육부 (~2028)</option>
                          <option value="2">다음세대부 (2029~)</option>
                        </select>
                        <input
                          type="date"
                          name="date"
                          aria-label="조직 적용일"
                          required
                          className={input}
                        />
                        <button className={button}>조직 적용</button>
                      </form>
                    </>
                  )}
                  {data.rights.approve && (
                    <>
                      <button
                        className={button}
                        onClick={() => write("review", plan, { reason: basis })}
                      >
                        검토 완료
                      </button>
                      <button
                        className={button}
                        onClick={() => write("reject", plan, { reason: basis })}
                      >
                        예산 반려
                      </button>
                    </>
                  )}
                </details>
              )}
              {plan.status === "DRAFT" && data.rights.approve && (
                <button
                  className={primary}
                  disabled={!!editing}
                  onClick={() => write("confirm", plan, { reason: basis })}
                >
                  다년도 예산 확정
                </button>
              )}
              {plan.status === "CONFIRMED" && data.rights.edit && plan.id === data.plans.at(-1)?.id && (
                <button className={button} onClick={() => write("supplement", plan)}>
                  추경 초안 만들기
                </button>
              )}
            </>
          )}
          {editing && (
            <form
              className="flex flex-wrap gap-2"
              onSubmit={(e) => {
                e.preventDefault();
                const form = new FormData(e.currentTarget);
                const patch: Record<string, unknown> = Object.fromEntries(form);
                for (const k of ["budget", "closed", "actual", "forecast"])
                  patch[k] = patch[k] === "" ? null : Number(patch[k]);
                write("edit", plan, {
                  reason: form.get("reason"),
                  changes: [{ ...patch, key: editing.key }],
                });
              }}
              key={editing.key}
            >
              {(
                [
                  "organization",
                  "department",
                  "item",
                  "account",
                  "report",
                  "budget",
                  "closed",
                  "actual",
                  "forecast",
                ] as const
              ).map((k, i) => (
                <label key={k}>
                  {
                    [
                      "조직",
                      "부서",
                      "비목",
                      "계정과목",
                      "보고서 행",
                      "편성액",
                      "전전년 결산",
                      "전년 실적",
                      "전년 결산예상",
                    ][i]
                  }
                  <input
                    className={input}
                    name={k}
                    required={i <= 5}
                    type={i >= 5 ? "number" : "text"}
                    min={i >= 5 ? 0 : undefined}
                    defaultValue={editing[k] ?? ""}
                  />
                </label>
              ))}
              <label>
                조정 사유
                <input className={input} name="reason" required />
              </label>
              <button className={primary}>조정 저장</button>
              <button type="button" className={button} onClick={() => edit(undefined)}>
                취소
              </button>
            </form>
          )}
          {lines.length > 0 && (
            <div className="overflow-x-auto space-y-3">
              <Totals lines={lines} year={year} />
              <details>
                <summary>보고서 항목별 편성액</summary>
                {report(lines).map((r) => (
                  <p key={r.name}>
                    {r.name} · {format(r.budget)}원
                  </p>
                ))}
              </details>
              <table className="whitespace-nowrap text-right text-xs">
                <thead>
                  <tr>
                    {[
                      "출처",
                      "조직 / 부서",
                      "비목 / 계정",
                      "보고서",
                      labels.closed,
                      labels.previous,
                      "전년 집행",
                      labels.forecast,
                      "남은 예상",
                      labels.budget,
                      "증감",
                      "증감률",
                    ].map((h) => (
                      <th key={h} className="p-2">
                        {h}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {lines.map((l) => (
                    <tr key={l.key} className="border-t">
                      <td>{l.key}</td>
                      <td>
                        {l.organization} / {l.department}
                      </td>
                      <td>
                        {l.item} / {l.account}
                      </td>
                      <td>{l.report}</td>
                      {[
                        l.closed,
                        l.previous,
                        l.actual,
                        l.forecast,
                        l.actual === null || l.forecast === null ? null : l.forecast - l.actual,
                        l.budget,
                        change(l).delta,
                      ].map((v, i) => (
                        <td key={i}>{format(v)}</td>
                      ))}
                      <td>{change(l).rate}</td>
                      <td>
                        {!preview && plan?.status === "DRAFT" && data.rights.edit && (
                          <button className={button} onClick={() => edit(l)}>
                            조정
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </fieldset>
      )}
    </>
  );
}
