import { useEffect, useRef, useState, type FormEvent } from "react";
import type { RequestApi } from "./workspace";
import { button, input, primary } from "./eapproval/common";
import { prefix, weekOf, net, remaining, kinds, type Preview, type View } from "./offerings";

type Props = { api: RequestApi; refresh: () => void };
const won = (n: number) => n.toLocaleString("ko-KR") + "원";
const today = () => new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Seoul" }).format(new Date());
export default function OfferingPanel(props: Props) {
  const [week, setWeek] = useState(weekOf(today()));
  return (
    <section className="space-y-3 rounded-xl bg-slate-50 p-3 text-sm">
      <label>
        주간 선택{" "}
        <input
          className={input}
          type="date"
          value={week}
          onChange={(e) => {
            if (e.target.value) setWeek(weekOf(e.target.value));
          }}
        />
      </label>
      <Week key={week} week={week} {...props} />
    </section>
  );
}
function Week({ week, api, refresh }: Props & { week: string }) {
  const [view, set] = useState<View>();
  const [error, fail] = useState("");
  const [preview, stage] = useState<Preview>();
  const [busy, lock] = useState(false);
  const [selected, select] = useState("");
  const [kind, choose] = useState("방문자");
  const [batch, size] = useState(1);
  const active = useRef(false);
  const path = (action: string) => prefix + action + "?week=" + week;
  const load = async () => {
    const v = await api<View>(path("list"));
    if (active.current) set(v);
  };
  const report = (e: unknown) => fail(e instanceof Error ? e.message : "저장 결과 확인 필요");
  useEffect(() => {
    active.current = true;
    void load().catch(report);
    return () => {
      active.current = false;
    };
  }, [api, week]);
  if (!view) return <p role="status">{error || "원장 조회 중…"}</p>;
  const { revision, summary: s, rows, rights, closed, donors, income, types, funds, history } = view;
  const row = rows.find((r) => r.id === selected) ?? rows.at(-1);
  async function run(fn: () => Promise<void>) {
    if (busy) return;
    lock(true);
    fail("");
    try {
      await fn();
    } catch (e) {
      report(e);
    } finally {
      lock(false);
    }
  }
  const submit = (action: string, build: (f: FormData) => object) => (e: FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const form = e.currentTarget,
      values = new FormData(form);
    void run(async () => {
      const result = await api<{ revision: number }>(path(action), {
        method: "POST",
        body: JSON.stringify({
          ...build(values),
          revision,
          request: crypto.randomUUID(),
        }),
      });
      if (result?.revision !== revision + 1) throw Error("저장 결과를 다시 확인하세요.");
      stage(undefined);
      form.reset();
      if (action === "receive" || action === "import") {
        size(1);
        select("");
      }
      await load();
      refresh();
    });
  };
  const number = (name: string, label: string, min = 1) => (
    <label>
      {label} <input className={input} type="number" min={min} step="1" required name={name} />
    </label>
  );
  const text = (name: string, label: string, required = true) => (
    <label>
      {label} <input className={input} name={name} maxLength={120} required={required} />
    </label>
  );
  const layout = "flex flex-wrap items-end gap-2 rounded-xl bg-white p-3";
  const donor = (
    <label>
      기부자 선택{" "}
      <select name="donor" className={input}>
        <option value="">미연결</option>
        {donors.map((d) => (
          <option key={d.id} value={d.id}>
            {d.kind} · {d.name} · {d.id}
          </option>
        ))}
      </select>
    </label>
  );
  const reason = (f: FormData) => ({ id: row?.id, reason: f.get("reason") });
  return (
    <>
      <button
        type="button"
        className={button}
        onClick={() =>
          void run(async () => {
            stage(undefined);
            await load();
          })
        }
      >
        수납 재조회
      </button>
      {error && (
        <p role="alert" className="text-rose-700">
          {error}
        </p>
      )}
      <fieldset disabled={busy} className="space-y-3 min-w-0">
        <p className="font-bold">
          {week} 주간 · {closed ? "마감 완료" : "입력 중"} · 수납 {won(s.gross)} · 반환 {won(s.returned)}{" "}
          · 순수납 {won(s.net)}
        </p>
        <p>
          배분 {won(s.allocated)} · 미배분 {won(s.unassigned)} · 현금 {won(s.cash)} · 계좌 {won(s.bank)}{" "}
          · 기타수입 {won(s.other)}
        </p>
        {[s.byService, s.byType, s.byBudget].map((group, i) => (
          <p key={i} className="break-all">
            {["예배별", "종류별", "예산별"][i]}{" "}
            {Object.entries(group)
              .map(([k, n]) => k + " " + won(n))
              .join(" · ")}
          </p>
        ))}
        {!closed && rights.enter && (
          <>
            <form
              className={layout}
              onSubmit={submit("receive", (f) => ({
                entries: Array.from({ length: batch }, (_, i) => ({
                  date: f.get("date"),
                  service: f.get("service"),
                  method: f.get("method" + i),
                  payer: f.get("payer" + i),
                  anonymous: f.has("anonymous" + i),
                  external: f.get("external" + i),
                  amount: Number(f.get("amount" + i)),
                })),
              }))}
            >
              <label>
                수납일 <input type="date" className={input} name="date" required defaultValue={week} />
              </label>
              {text("service", "예배명")}
              {Array.from({ length: batch }, (_, i) => (
                <div className="flex flex-wrap items-end gap-2 w-full" key={i}>
                  <label>
                    수단{" "}
                    <select className={input} name={"method" + i}>
                      <option>현금</option>
                      <option>계좌</option>
                    </select>
                  </label>
                  {text("external" + i, "거래 번호")}
                  {text("payer" + i, "입금자", false)}
                  <label>
                    <input type="checkbox" name={"anonymous" + i} /> 무명 합계
                  </label>
                  {number("amount" + i, "수납액")}
                </div>
              ))}
              <button type="button" className={button} onClick={() => size(batch + 1)}>
                일괄 입력 행 추가
              </button>
              {batch > 1 && (
                <button type="button" className={button} onClick={() => size(batch - 1)}>
                  마지막 행 제거
                </button>
              )}
              <button className={primary}>수납 저장</button>
            </form>
            <details>
              <summary>헌금대장 가져오기</summary>
              <p>
                XLSX 첫 행 · 일자, 예배, 수단(현금/계좌), 입금자(또는 무명), 금액, 거래ID. 모든 시트와
                주간을 함께 검증합니다.
              </p>
              <label>
                헌금 XLSX{" "}
                <input
                  type="file"
                  accept=".xlsx"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    e.target.value = "";
                    stage(undefined);
                    if (file)
                      void run(async () => {
                        const body = new FormData();
                        body.set("file", file);
                        stage(await api<Preview>(path("preview"), { method: "POST", body }));
                      });
                  }}
                />
              </label>
              {preview && (
                <form onSubmit={submit("import", () => ({ digest: preview.digest }))}>
                  <div className="max-h-64 overflow-auto">
                    {preview.rows.map((r, i) => (
                      <p key={i}>
                        {r.source.sheet}!{r.source.row} · {r.date} · {r.service} · {r.method} · {r.payer}{" "}
                        · {won(r.amount)}{" "}
                        {r.error || (r.candidates?.length ? "중복 후보 " + r.candidates.join(", ") : "")}
                      </p>
                    ))}
                  </div>
                  <button className={primary} disabled={preview.rows.some((r) => r.error)}>
                    검증한 {preview.rows.length}건 수납
                  </button>
                </form>
              )}
            </details>
          </>
        )}
        {!closed && rights.edit && (
          <>
            <form
              className={layout}
              onSubmit={submit("donor", (f) => ({
                kind,
                name: f.get("name"),
                memberId: kind === "교인" ? Number(f.get("member")) : undefined,
              }))}
            >
              <label>
                기부자 구분{" "}
                <select className={input} value={kind} onChange={(e) => choose(e.target.value)}>
                  {kinds.map((k) => (
                    <option key={k}>{k}</option>
                  ))}
                </select>
              </label>
              {kind === "교인" ? (
                <label>
                  교인 참조{" "}
                  <select name="member" required className={input}>
                    <option value="">직접 선택</option>
                    {view.members.map((m) => (
                      <option key={m.id} value={m.id}>
                        {m.name} #{m.id}
                      </option>
                    ))}
                  </select>
                </label>
              ) : (
                text("name", "기부자 이름")
              )}
              <button className={button}>기부자 등록</button>
            </form>
            <form className={layout} onSubmit={submit("type", (f) => ({ name: f.get("name") }))}>
              {text("name", "교회별 헌금 종류")}
              <button className={button}>종류 추가</button>
            </form>
          </>
        )}
        {row && (
          <>
            <label>
              원거래 선택{" "}
              <select className={input} value={row.id} onChange={(e) => select(e.target.value)}>
                {rows.map((r) => (
                  <option key={r.id} value={r.id}>
                    {r.id} · {r.date} · {r.payer} · {won(net(r))}
                  </option>
                ))}
              </select>
            </label>
            <p>
              {row.service} · {row.method} · {row.status} {row.donor} · {row.receipt} · 미배분 잔액{" "}
              {won(remaining(row))}
            </p>
            {row.source && (
              <p>
                {row.source.sheet}!{row.source.row} · {row.source.digest.slice(0, 12)}
              </p>
            )}
            {!!row.candidates.length && <p>입금 매칭 후보 {row.candidates.join(", ")} · 확인 필요</p>}
            {row.allocations.map((a) => (
              <p key={a.id}>
                {a.type} · {won(a.amount)} · 발급 {a.eligibility} {a.purpose} {a.budget?.report}{" "}
                {funds.find((f) => f.id === a.fund)?.name}
              </p>
            ))}
            <details>
              <summary>원거래 및 처리 이력</summary>
              <p>
                {row.parent} · 최초 {won(row.amount)} · 분리 {won(row.transferred)} · 반환{" "}
                {won(row.returned)}
              </p>
              {row.events.map((e) => (
                <p key={e.id}>
                  {e.at} · 담당 #{e.actor} · {e.action} {e.reason} {e.donor} {e.date}{" "}
                  {e.amount && won(e.amount)}
                </p>
              ))}
            </details>
            {!closed && net(row) > 0 && (
              <div key={row.id} className="space-y-2">
                {rights.enter && remaining(row) > 0 && (
                  <form
                    className={layout}
                    onSubmit={submit("allocate", (f) => ({
                      id: row.id,
                      type: f.get("type"),
                      amount: Number(f.get("amount")),
                      purpose: f.get("purpose"),
                      fund: Number(f.get("fund")) || undefined,
                      budget: income.find((i) => i.line === Number(f.get("line"))),
                    }))}
                  >
                    <label>
                      배분 종류{" "}
                      <select name="type" className={input}>
                        {types.map((t) => (
                          <option key={t}>{t}</option>
                        ))}
                      </select>
                    </label>
                    {number("amount", "배분액")}
                    <label>
                      지정기금 선택{" "}
                      <select className={input} name="fund">
                        <option value="">없음</option>
                        {funds.map((f) => (
                          <option value={f.id} key={f.id}>
                            {f.name}
                          </option>
                        ))}
                      </select>
                    </label>
                    {text("purpose", "용도", false)}
                    <label>
                      수입 비목{" "}
                      <select className={input} name="line">
                        <option value="">미연결</option>
                        {income
                          .filter((i) => i.year === Number(row.date.slice(0, 4)))
                          .map((i) => (
                            <option key={i.line} value={i.line}>
                              {i.name} · {i.report}
                            </option>
                          ))}
                      </select>
                    </label>
                    <button className={primary}>배분 저장</button>
                  </form>
                )}
                {rights.edit && (
                  <>
                    <form
                      className={layout}
                      onSubmit={submit(row.anonymous ? "split" : "link", (f) => ({
                        ...reason(f),
                        donor: f.get("donor"),
                        amount: Number(f.get("amount")),
                        status: f.get("status"),
                      }))}
                    >
                      {donor}
                      {row.anonymous ? (
                        number("amount", "무명 분리액")
                      ) : (
                        <label>
                          확인 상태{" "}
                          <select name="status" className={input}>
                            <option>확인 대기</option>
                            <option>확인 완료</option>
                            <option>보류</option>
                          </select>
                        </label>
                      )}
                      {text("reason", "확인 근거")}
                      <button className={button}>
                        {row.anonymous ? "무명 분리" : "기부자 확인 저장"}
                      </button>
                    </form>
                    <form className={layout} onSubmit={submit("review", reason)}>
                      {text("reason", "미확인·미배분·중복 검토 사유")}
                      <button className={button}>담당 검토 기록</button>
                    </form>
                  </>
                )}
                {rights.refund && (
                  <form
                    className={layout}
                    onSubmit={submit("refund", (f) => ({
                      ...reason(f),
                      allocation:f.get("allocation"),
                      amount: Number(f.get("amount")),
                      date: f.get("date"),
                    }))}
                  >
                    <label>
                      반환일{" "}
                      <input
                        type="date"
                        name="date"
                        className={input}
                        required
                        min={row.date}
                        defaultValue={today() < row.date ? row.date : today()}
                      />
                    </label>
                    <label>반환 대상 배분 <select className={input} name="allocation">
                    <option value="">미배분 우선 · 복수 지정/발급분은 직접 선택</option>
                    {row.allocations.filter(a=>a.amount).map(a=><option key={a.id} value={a.id}>{a.type} {a.id} · {won(a.amount)}</option>)}
                    </select></label>
                    {number("amount", "반환액")}
                    {text("reason", "반환 사유")}
                    <button className={button}>반환 기록</button>
                  </form>
                )}
              </div>
            )}
          </>
        )}
        {rights.close &&
          (!closed ? (
            <form
              className={layout}
              onSubmit={submit("close", (f) => ({
                cash: Number(f.get("cash")),
                bank: Number(f.get("bank")),
              }))}
            >
              {number("cash", "현금 실사액", 0)}
              {number("bank", "계좌 순수납액", 0)}
              <button className={primary}>주간 마감 확정</button>
            </form>
          ) : (
            <form className={layout} onSubmit={submit("reopen", reason)}>
              {text("reason", "정정 사유")}
              <button className={button}>정정 재개</button>
            </form>
          ))}
        {history.map((h) => (
          <p key={h.revision}>
            마감 #{h.revision} · {won(h.summary.net)} · 담당 #{h.event.actor}{" "}
            {h.reopen && "재개 " + h.reopen.reason}
          </p>
        ))}
      </fieldset>
    </>
  );
}
