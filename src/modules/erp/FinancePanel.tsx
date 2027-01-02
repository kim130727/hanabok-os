import { useEffect, useState, type FormEvent } from "react";
import { rollup, financePath, reportTable, titles, type BookView } from "./financeReport";
import { preview, workbook } from "./reportExport";
import { button, input, primary } from "./eapproval/common";
import { save } from "./eapproval/api";
import type { RequestApi } from "./workspace";

const won = (n: number) => n.toLocaleString("ko-KR") + "원";
const bar = "flex flex-wrap items-end gap-2 p-3 rounded-xl bg-slate-50";
type Props = { api: RequestApi };
export default function FinancePanel({ api }: Props) {
  const [year, y] = useState(new Date().getFullYear()),
    [month, m] = useState(0);
  return (
    <section aria-label="결산 및 보고서" className="space-y-3 min-w-0 p-2 text-sm">
      <div className={bar}>
        <strong>결산 및 보고서</strong>
        <label>
          보고 회기
          <select className={input} value={year} onChange={(e) => y(+e.target.value)}>
            {Array.from({ length: 10 }, (_, i) => (
              <option key={i}>{2026 + i}</option>
            ))}
          </select>
        </label>
        <label>
          대상 기간
          <select className={input} value={month} onChange={(e) => m(+e.target.value)}>
            {Array.from({ length: 13 }, (_, i) => (
              <option key={i} value={i}>
                {i ? i + "월" : "연간"}
              </option>
            ))}
          </select>
        </label>
      </div>
      <Period key={year + "-" + month} api={api} year={year} month={month} />
    </section>
  );
}
function Period({ api, year, month }: Props & { year: number; month: number }) {
  const [movement, mode] = useState("기금 사용");
  const [data, set] = useState<BookView>(),
    [error, fail] = useState(""),
    [busy, lock] = useState(false);
  const [idx, pick] = useState(0),
    [department, dep] = useState(""),
    [fund, choose] = useState(""),
    [edition, select] = useState(0);
  const path = (action: string) => financePath + action + "?year=" + year + "&month=" + month;
  const list = (n = 0) => api<BookView>(path("list") + "&edition=" + n);
  const handle = (e: unknown) => fail(e instanceof Error ? e.message : "처리 결과 확인 필요");
  useEffect(() => {
    let current = true;
    void list()
      .then((v) => {
        if (current) set(v);
      })
      .catch(handle);
    return () => {
      current = false;
    };
  }, [api]);
  const run = async (fn: () => Promise<void>) => {
    if (busy) return;
    lock(true);
    fail("");
    try {
      await fn();
    } catch (e) {
      handle(e);
    } finally {
      lock(false);
    }
  };
  const load = async (n = 0) => {
    set(await list(n));
    select(n);
    dep("");
    choose("");
  };
  const send = (action: string, b: object = {}) =>
    void run(async () => {
      const result = await api<{ ok: boolean }>(path(action), {
        method: "POST",
        body: JSON.stringify({ ...b, request: crypto.randomUUID() }),
      });
      if (!result.ok) throw Error("처리 실패");
      await load();
    });
  const form = (action: string) => (e: FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const f = new FormData(e.currentTarget);
    send(action, {
      ...Object.fromEntries(f),
      amount: Number(f.get("amount")),
      from: Number(f.get("from")),
      to: Number(f.get("to")),
    });
  };
  if (!data) return <p role="status">{error || "조회 중…"}</p>;
  const { publicOnly, current: r, canEdit, canClose, locked } = data;
  const visible = publicOnly ? data.published : r;
  if (!visible) return <p>공개 가능한 확정본이 없습니다.</p>;
  const index = publicOnly ? 7 : idx;
  const table = reportTable(visible, index, department, fund);
  const editable = r && !locked && !edition;
  const peak = Math.max(
    1,
    ...table.rows.flatMap((row) => row.filter((x): x is number => typeof x === "number")),
  );
  return (
    <>
      {error && (
        <p role="alert" className="text-rose-700">
          {error}
        </p>
      )}
      <fieldset disabled={busy} className="space-y-3 min-w-0">
        {r && (
          <div className={bar}>
            <span>
              교회 {r.church} · 예산 버전 {r.version} · {locked ? "마감 완료" : "대사 중"}
            </span>
            <label>
              결산 이력
              <select
                className={input}
                value={edition}
                onChange={(e) => {
                  const n = +e.target.value;
                  void run(() => load(n));
                }}
              >
                <option value="0">현재</option>
                {data.history.map((h) => (
                  <option key={h.edition} value={h.edition}>
                    확정 {h.edition}
                  </option>
                ))}
              </select>
            </label>
            <button className={button} onClick={() => void run(() => load(edition))}>
              결산 재조회
            </button>
          </div>
        )}
        {r && (
          <>
            {data.history.map((h) => (
              <p key={h.edition}>
                확정 {h.edition} · 수입 {won(h.income)} · 지출 {won(h.expense)} · 현재 순액 차이{" "}
                {won(r.balance - h.income + h.expense)} {h.reason}
              </p>
            ))}
            <p>
              전표 {r.entries}건 · 전표 차이 {won(r.difference)} · 기금 차이 {won(r.fundGap)} · 계좌 대조{" "}
              {won(r.bank)} {data.carry !== undefined && "· 전기 이월 " + won(data.carry)}
            </p>
            {r.issues.map((msg, i) => (
              <p key={i} className="text-rose-700 break-all">
                {msg}
              </p>
            ))}
            {editable && canEdit && (
              <>
                <button className={primary} onClick={() => send("post")}>
                  미전표 거래 일괄 분개
                </button>
                <details>
                  <summary>기금 사용 · 대체 · 계좌 이동 · 지급 취소</summary>
                  <form className={bar} onSubmit={form("move")}>
                    <label>
                      구분
                      <select
                        className={input}
                        name="kind"
                        value={movement}
                        onChange={(e) => mode(e.target.value)}
                      >
                        {["기금 사용", "기금 대체", "외부 대체", "계좌 이동"].map((k) => (
                          <option key={k}>{k}</option>
                        ))}
                      </select>
                    </label>
                    {(movement === "기금 대체" || movement === "계좌 이동"
                      ? ["from", "to"]
                      : ["from"]
                    ).map((name, i) => (
                      <label key={name}>
                        {i ? "도착" : "출발"}
                        <select className={input} name={name}>
                          {movement === "계좌 이동" ? (
                            <>
                              <option value="1">예금 계좌</option>
                              <option value="4">보조 계좌</option>
                            </>
                          ) : (
                            r.funds.map((f) => (
                              <option value={f.id} key={f.id}>
                                {f.name}
                              </option>
                            ))
                          )}
                        </select>
                      </label>
                    ))}
                    <input type="date" name="date" aria-label="이동일" required className={input} />
                    <input
                      type="number"
                      min="1"
                      name="amount"
                      placeholder="이동 금액"
                      required
                      className={input}
                    />
                    <input name="reason" placeholder="근거" required className={input} />
                    <button className={button}>이동 기록</button>
                  </form>
                  {r.cancelable.map((c) => (
                    <form key={c.key} className={bar} onSubmit={form("void")}>
                      {c.key} {won(c.amount)}
                      <input type="hidden" name="key" value={c.key} />
                      <input name="reason" required placeholder="지급 취소 사유" className={input} />
                      <button className={button}>지급 취소</button>
                    </form>
                  ))}
                </details>
                <details>
                  <summary>은행 입금 대조 등록</summary>
                  <form
                    className={bar}
                    onSubmit={(e) => {
                      e.preventDefault();
                      const f = new FormData(e.currentTarget);
                      void run(async () => {
                        await api("/api/v1/erp/bank-reconciliations/", {
                          method: "POST",
                          body: JSON.stringify({
                            external_key: f.get("external"),
                            tx_date: f.get("date"),
                            amount: Number(f.get("amount")),
                          }),
                        });
                        await load();
                      });
                    }}
                  >
                    <input name="external" placeholder="외부 거래 번호" className={input} required />
                    <input name="date" type="date" aria-label="은행 입금일" className={input} required />
                    <input
                      name="amount"
                      type="number"
                      min="1"
                      placeholder="입금액"
                      className={input}
                      required
                    />
                    <button className={button}>입금 대조</button>
                  </form>
                </details>
              </>
            )}
            {editable && canClose && (
              <button disabled={!!r.issues.length} className={primary} onClick={() => send("close")}>
                {month ? "월마감 확정" : "연마감 확정"}
              </button>
            )}
            {locked && !edition && ((canEdit && !data.reopen) || (canClose && data.reopen)) && (
              <form className={bar} onSubmit={form(canEdit ? "request" : "reopen")}>
                {data.reopen}
                <input name="reason" placeholder="재개방 근거" required className={input} />
                <button className={button}>{canEdit ? "재개방 요청" : "재개방 승인"}</button>
              </form>
            )}
            <details>
              <summary>일별 · 주간별 수지 대조</summary>
              {[false, true].map((weekly) => (
                <div key={String(weekly)}>
                  <b>{weekly ? "주간 시작일" : "거래일"}</b>
                  {rollup(r.traces, weekly).map((t) => (
                    <p key={t.date}>
                      {t.date} · 수입 {won(t.income)} · 지출 {won(t.expense)}
                    </p>
                  ))}
                </div>
              ))}
            </details>
            <details>
              <summary>원거래 · 주간 마감 · 비목 추적</summary>
              {r.traces.map((t, i) => (
                <p className="break-all" key={i}>
                  {t.date} {t.kind} {won(t.amount)} · {t.key} · {t.source} {t.entry} · 마감 {t.week} ·
                  배분 {t.allocation} · 예산 {t.version} / {t.line} {t.related}
                </p>
              ))}
            </details>
          </>
        )}
        <div className={bar}>
          {r && (
            <>
              <label>
                보고서 선택
                <select
                  className={input}
                  value={index}
                  onChange={(e) => {
                    pick(+e.target.value);
                    dep("");
                    choose("");
                  }}
                >
                  {titles.map((t, i) => (
                    <option key={t} value={i}>
                      {t}
                    </option>
                  ))}
                </select>
              </label>
              {[0, 1, 2, 3, 5].includes(index) && (
                <label>
                  부서
                  <select className={input} value={department} onChange={(e) => dep(e.target.value)}>
                    <option value="">전체</option>
                    {[...new Set([...r.budgets, ...r.traces].map((b) => b.department))].map((d) => (
                      <option key={d}>{d}</option>
                    ))}
                  </select>
                </label>
              )}
              {[0, 1, 4, 5].includes(index) && (
                <label>
                  기금
                  <select className={input} value={fund} onChange={(e) => choose(e.target.value)}>
                    <option value="">전체</option>
                    {r.funds.map((f) => (
                      <option key={f.id} value={f.id}>
                        {f.name}
                      </option>
                    ))}
                  </select>
                </label>
              )}
            </>
          )}
          <button className={button} onClick={() => void run(async () => preview(table))}>
            A4 미리보기 · PDF
          </button>
          <button
            className={button}
            onClick={() =>
              void run(async () => save(new Blob([await workbook(table)]), table.title + ".xlsx"))
            }
          >
            보고서 XLSX
          </button>
        </div>
        <h3 className="font-bold text-indigo-900">{table.title}</h3>
        {[2, 3].includes(index) && (
          <p>집행은 선택 기간 기준이며 예약·가용은 해당 원장 조회 시점 기준입니다.</p>
        )}
        <p>{table.caption}</p>
        {index === 5 && (
          <div className="space-y-1">
            {table.rows.map((row) => (
              <div key={row[0]} className="grid grid-cols-[3rem_1fr]">
                <span>{row[0]}</span>
                <div>
                  {[1, 2].map((i) => (
                    <div
                      key={i}
                      title={won(+row[i])}
                      className={i === 1 ? "bg-indigo-500 h-2" : "bg-orange-500 h-2"}
                      style={{ width: (100 * Number(row[i])) / peak + "%" }}
                    />
                  ))}
                </div>
              </div>
            ))}
            <p>남색 수입 · 주황 지출</p>
          </div>
        )}
        <div className="overflow-x-auto">
          <table className="w-full text-right whitespace-nowrap">
            <thead>
              <tr>
                {table.headers.map((h) => (
                  <th className="p-2" key={h}>
                    {h}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {table.rows.map((row, i) => (
                <tr key={i} className="border-t">
                  {row.map((v, j) => (
                    <td key={j} className="p-2">
                      {typeof v === "number" ? v.toLocaleString("ko-KR") : v}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </fieldset>
    </>
  );
}
