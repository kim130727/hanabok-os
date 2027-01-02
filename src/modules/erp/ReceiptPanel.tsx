import { useEffect, useState, type FormEvent } from "react";
import type { RequestApi } from "./workspace";
import {
  base,
  format,
  watermark,
  metric,
  metrics,
  totals,
  type Metric,
  type Center,
  type Item,
} from "./receiptCenter";
import { button, input, primary } from "./eapproval/common";
const won = (n: number) => n.toLocaleString("ko-KR") + "원";
const layout = "flex flex-wrap items-end gap-2 rounded-xl bg-slate-50 p-3";
const text = (name: string, label: string, value = "", required = true) => (
  <label>
    {label}
    <input className={input} name={name} defaultValue={value} maxLength={120} required={required} />
  </label>
);
const amount = (value: number) => (
  <label>
    처리 금액
    <input className={input} type="number" name="amount" defaultValue={value} min={1} required />
  </label>
);
const choices = (name: string, title: string, values: string[]) => (
  <label>
    {title}
    <select name={name} className={input}>
      {values.map((v) => (
        <option key={v}>{v}</option>
      ))}
    </select>
  </label>
);
const proof = (
  <>
    {text("reason", "사유")}
    {text("proof", "증빙 참조")}
  </>
);
type Props = { api: RequestApi };
export default function ReceiptPanel({ api }: Props) {
  const [year, setYear] = useState(new Date().getFullYear());
  const [issuer, setIssuer] = useState("MAIN");
  return (
    <section aria-label="기부금영수증 발급센터" className="min-w-0 text-sm space-y-3 p-2">
      <h3 className="font-bold text-indigo-800">기부금영수증 발급센터</h3>
      <p className="text-rose-700">{watermark} · 운영 제출 비활성</p>
      <div className={layout}>
        <label>
          발급단체
          <select className={input} value={issuer} onChange={(e) => setIssuer(e.target.value)}>
            <option value="MAIN">주 발급단체</option>
            <option value="SECOND">별도 발급단체</option>
          </select>
        </label>
        <label>
          기부 귀속연도
          <select className={input} value={year} onChange={(e) => setYear(Number(e.target.value))}>
            {Array.from({ length: 101 }, (_, i) => (
              <option key={i}>{2000 + i}</option>
            ))}
          </select>
        </label>
      </div>
      <Period api={api} key={year + issuer} year={year} issuer={issuer} />
    </section>
  );
}
function Period({ api, year, issuer }: Props & { year: number; issuer: string }) {
  const [data, set] = useState<Center>();
  const [busy, lock] = useState(false),
    [error, fail] = useState(""),
    [notice, msg] = useState("");
  const [filter, choose] = useState<Metric | "all" | "unapplied">("all"),
    [donor, group] = useState(""),
    [key, select] = useState("");
  const path = (action: string) => base + action + "?year=" + year + "&issuer=" + issuer;
  const list = () => api<Center>(path("list"));
  const handle = (e: unknown) => fail(e instanceof Error ? e.message : "요청 확인 필요");
  useEffect(() => {
    let current = true;
    list()
      .then((v) => {
        if (current) set(v);
      })
      .catch((e) => {
        if (current) handle(e);
      });
    return () => {
      current = false;
    };
  }, [api]);
  if (!data) return <p role="status">{error || "조회 중…"}</p>;
  const { revision, items, role, issues, batches, policies, audit } = data;
  const p = policies.at(-1),
    review = role === "review",
    approve = role === "approve",
    self = role === "self";
  const sums = totals(items);
  const filtered = items.filter(
    (i) =>
      filter === "all" ||
      (filter === "unapplied"
        ? i.decision === "대상" && i.application === "미신청"
        : metric(i, filter) > 0),
  );
  const rows = filtered.filter((i) => !donor || (i.donor ?? "미확인") === donor);
  const row = rows.find((i) => i.key === key) ?? rows[0];
  const label = (i: Item) => i.date + " · " + i.type + " · " + won(i.amount) + " · " + i.key;
  const send = async (action: string, body: object = {}) => {
    if (busy) return;
    lock(true);
    fail("");
    msg("");
    try {
      const res = await api<{ ok?: boolean; id?: string; text?: string; updated?: number }>(
        path(action),
        { method: "POST", body: JSON.stringify({ ...body, revision, request: crypto.randomUUID() }) },
      );
      if (res.text) {
        const url = URL.createObjectURL(new Blob([res.text], { type: "application/json" }));
        const a = document.createElement("a");
        a.download = "TEST-" + year + "-" + action + ".json";
        a.href = url;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 5000);
      } else if (!res.ok && !res.id && res.updated === undefined) throw Error("처리 결과 확인 필요");
      const fresh = await list();
      set(fresh);
      msg(
        res.updated !== undefined
          ? "결과 반영 " + res.updated + "건"
          : res.text
            ? "테스트용 파일 생성"
            : "저장 완료",
      );
    } catch (e) {
      handle(e);
    } finally {
      lock(false);
    }
  };
  const form =
    (action: string, extra: object = {}) =>
    (e: FormEvent<HTMLFormElement>) => {
      e.preventDefault();
      const fields = Object.fromEntries(new FormData(e.currentTarget));
      void send(action, {
        ...fields,
        ...extra,
        ...("amount" in fields ? { amount: Number(fields.amount) } : {}),
      });
    };
  const act = (action: string, title: string, body: object = {}) => (
    <button type="button" className={button} onClick={() => void send(action, body)}>
      {title}
    </button>
  );
  const reset = (f: typeof filter) => {
    choose(f);
    group("");
    select("");
  };
  return (
    <>
      <div role="status" className="text-indigo-800">
        {notice}
      </div>
      {error && (
        <p role="alert" className="text-rose-700">
          {error}
        </p>
      )}
      <fieldset disabled={busy} className="space-y-3 min-w-0">
        <p>
          {year}년 · {self ? "본인 조회" : approve ? "승인 담당" : "검토 담당"} · {p?.name ?? issuer}
        </p>
        <button className={button} onClick={() => void list().then(set).catch(handle)}>
          발급 내역 재조회
        </button>
        {!self && (
          <p>
            모의 자격 {p?.verified ? "확인" : "미확인"} · 적용 규칙 {p?.rule ?? "미설정"} · 전자발급
            의무와 3억원 경계값은 별도 확인 필요
          </p>
        )}
        {review && (
          <details>
            <summary>발급단체 및 연도별 설정</summary>
            <form
              key={p?.version}
              className={layout}
              onSubmit={(e) => {
                const verified = new FormData(e.currentTarget).has("verified");
                form("config", { verified })(e);
              }}
            >
              {text("name", "단체명", p?.name)}
              {text("manager", "담당자", p?.manager)}
              {text("rule", "규칙 버전", p?.rule ?? "TEST-" + year)}
              {text("form", "모의 양식", p?.form ?? format)}
              {text("proof", "자격 증빙 참조", p?.evidence)}
              <label>
                <input type="checkbox" name="verified" defaultChecked={p?.verified} /> 모의 자격 확인
              </label>
              <button className={primary}>단체 설정 저장</button>
            </form>
            {policies.map((v) => (
              <p key={v.version}>
                #{v.version} · {v.name} · {v.manager} · {v.rule} · {v.form} · {v.evidence} · {v.at}
              </p>
            ))}
          </details>
        )}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
          {(Object.keys(metrics) as Metric[]).map((k) => (
            <button
              key={k}
              className="min-w-0 rounded-xl bg-slate-100 p-2 text-left break-all"
              aria-pressed={filter === k}
              onClick={() => reset(k)}
            >
              {metrics[k]}
              <strong className="block text-indigo-700">
                {k === "open" ? sums[k] + "건" : won(sums[k])}
              </strong>
            </button>
          ))}
        </div>
        <button className={button} onClick={() => reset("all")}>
          전체 내역
        </button>
        <button className={button} onClick={() => reset("unapplied")}>
          미신청 대상자
        </button>
        {!self && (
          <label>
            기부자별 합계
            <select
              className={input}
              value={donor}
              onChange={(e) => {
                group(e.target.value);
                select("");
              }}
            >
              <option value="">전체 기부자</option>
              {[...new Set(filtered.map((i) => i.donor ?? "미확인"))].map((id) => (
                <option key={id} value={id}>
                  {id} · {won(totals(filtered.filter((i) => (i.donor ?? "미확인") === id)).amount)}
                </option>
              ))}
            </select>
          </label>
        )}
        {!row ? (
          <p>해당 내역이 없습니다.</p>
        ) : (
          <div className="space-y-2 min-w-0 break-words" key={row.key}>
            <label>
              수납·배분 명세
              <select
                className={input + " max-w-full"}
                value={row.key}
                onChange={(e) => select(e.target.value)}
              >
                {rows.map((i) => (
                  <option key={i.key} value={i.key}>
                    {label(i)}
                  </option>
                ))}
              </select>
            </label>
            <p>
              {row.donor ?? "미확인"} · {row.type} {row.purpose} · 배분 {won(row.original)} · 반환{" "}
              {won(row.returned)} · 순액 {won(row.amount)}
            </p>
            <p>
              판정 {row.decision} · {row.reason} · 신청 {row.application} {row.message} · 발급{" "}
              {row.status}
            </p>
            <p>
              유효 {won(row.valid)} · 처리 중 {won(row.pending)} · 가능 {won(row.available)}
            </p>
            {!self && (
              <p>
                원본 {row.origin} · 수납 {row.source} · 배분 {row.key} · 마감 #{row.closing} · 반환{" "}
                {row.returns.join(", ")} · 중복 후보 {row.candidates}건 · 미배분 {won(row.unassigned)}
              </p>
            )}
            {self && (
              <>
                {["미신청", "보완 요청"].includes(row.application) &&
                  act("apply", "영수증 신청", { key: row.key })}
                {row.application !== "미신청" && act("withdraw", "신청 취소", { key: row.key })}
              </>
            )}
            {review && (
              <>
                {!row.blocked && (
                  <form className={layout} onSubmit={form("review", { key: row.key })}>
                    {choices("status", "대상 판정", ["보류", "제외", "대상"])}
                    {text("reason", "판정 근거")}
                    <button className={primary}>판정 저장</button>
                  </form>
                )}
                {["접수", "보완 요청"].includes(row.application) && (
                  <form className={layout} onSubmit={form("application", { key: row.key })}>
                    {choices("status", "신청 처리", ["보완 요청", "처리 완료"])}
                    {text("reason", "신청 답변")}
                    <button className={button}>신청 상태 저장</button>
                  </form>
                )}
                <details>
                  <summary>단체 배정 및 기존 발급 이관</summary>
                  <form
                    className={layout}
                    onSubmit={form("assign", {
                      key: row.key,
                      to: issuer === "MAIN" ? "SECOND" : "MAIN",
                    })}
                  >
                    {text("reason", "배정 사유")}
                    <button className={button}>다른 단체로 원거래 배정</button>
                  </form>
                  <form className={layout} onSubmit={form("migrate", { key: row.key })}>
                    {choices("channel", "기존 발급", ["종이", "전자"])}
                    {text("external", "발급번호")}
                    {text("proof", "이관 증빙")}
                    {amount(row.available)}
                    <button className={button}>기존 이력 등록</button>
                  </form>
                </details>
              </>
            )}
            {approve && row.available > 0 && !row.pending && (
              <form className={layout} onSubmit={form("approve", { key: row.key })}>
                {amount(row.available)}
                <button className={primary}>모의 발급 승인</button>
              </form>
            )}
            {issues
              .filter((i) => i.key === row.key)
              .map((i) => (
                <div className="p-2 border rounded-xl" key={i.id}>
                  <p>
                    {i.id} · {i.channel} · {i.phase} · 최초 {won(i.original)} → 현재 {won(i.amount)}{" "}
                    {i.external}
                  </p>
                  {i.phase === "발급 완료" && act("copy", "테스트용 사본", { id: i.id })}
                  {review && i.phase === "결과 대기" && (
                    <form className={layout} onSubmit={form("manual", { id: i.id, amount: i.amount })}>
                      {choices("status", "수동 결과", ["오류", "성공"])}
                      {text("external", "외부 발급번호", "", false)}
                      {text("proof", "결과 증빙")}
                      <button className={button}>수동 결과 저장</button>
                    </form>
                  )}
                  {review && !i.change && ["발급 완료", "정정 대기"].includes(i.phase) && (
                    <form className={layout} onSubmit={form("change", { id: i.id })}>
                      {choices("kind", "변경 구분", ["정정", "취소"])}
                      <label>
                        정정 후 금액
                        <input
                          type="number"
                          min="0"
                          className={input}
                          name="amount"
                          defaultValue={row.amount}
                        />
                      </label>
                      {proof}
                      <button className={button}>정정·취소 요청</button>
                    </form>
                  )}
                  {i.change && (
                    <p>
                      {i.change.kind} 요청 · {won(i.change.amount)}
                    </p>
                  )}
                  {approve && i.change && (
                    <form
                      className={layout}
                      onSubmit={(e) =>
                        form("resolve", {
                          id: i.id,
                          confirmed: new FormData(e.currentTarget).get("result") === "확인",
                        })(e)
                      }
                    >
                      {choices("result", "처리 결과", ["반려", "확인"])}
                      {proof}
                      <button className={button}>정정·취소 결과 반영</button>
                    </form>
                  )}
                </div>
              ))}
          </div>
        )}
        {review && (
          <div className="rounded-xl p-3 space-y-2 border">
            <h4 className="font-bold">모의 일괄 처리</h4>
            {act("generate", "승인분 묶음 생성")}
            {batches.map((g) => (
              <div key={g.id}>
                <p>
                  묶음 {g.id} · {g.count}건 · {won(g.total)} · #{g.actor} · {g.at}
                </p>
                {g.ids.every((id) => issues.some((i) => i.id === id && i.phase === "자료 생성")) && (
                  <>
                    {act("download", "모의 파일 다운로드", { batch: g.id })}
                    {act("wait", "결과 대기로 전환", { batch: g.id })}
                  </>
                )}
              </div>
            ))}
            <label>
              모의 결과 JSON
              <input
                type="file"
                accept=".json"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  e.target.value = "";
                  if (!file) return;
                  if (file.size > 5242880) return fail("5MB 이하 모의 결과만 허용합니다.");
                  void file
                    .text()
                    .then((text) => send("results", { text }))
                    .catch(handle);
                }}
              />
            </label>
            <p>
              모의 파일의 status는 성공·오류·미확인 중 하나입니다. 성공 행에만 external 번호를
              입력합니다.
            </p>
          </div>
        )}
        {!self && (
          <details>
            <summary>감사 이력</summary>
            {[...audit].reverse().map((a, i) => (
              <p className="break-all" key={i}>
                {a.at} · #{a.actor} · {a.key} {a.action} {a.reason} {a.proof}{" "}
                {a.before !== undefined && a.after !== undefined && won(a.before) + " → " + won(a.after)}
              </p>
            ))}
          </details>
        )}
      </fieldset>
    </>
  );
}
