import { ApprovalFilters } from "./ApprovalFilters";
import { checkPaymentInput, emptyFilter, methods, type ReviewPort, type ReviewedQueue, type ApprovalFields } from "./paymentReview";
import { useEffect, useState } from "react";
import type { Payable } from "../contracts/v1/ports";
import { button, primary, input, panel } from "./eapproval/common";
import { errorText } from "./eapproval/api";
const won = (n: number) => n.toLocaleString("ko-KR") + "원";
export function PaymentQueue({
  api,
  onPaid,
  canOpen,
}: {
  api: ReviewPort;
  onPaid?: () => void;
  canOpen?: (p: Payable) => boolean;
}) {
  const [filter, setFilter] = useState(emptyFilter);
  const [departments, setDepartments] = useState<string[]>([]);
  const [method, setMethod] = useState("");
  const [paidDate, setPaidDate] = useState("");
  const [page, go] = useState(1),
    [data, set] = useState<ReviewedQueue>(),
    [error, msg] = useState(""),
    [target, select] = useState<Payable & ApprovalFields>(),
    [value, edit] = useState(""),
    [busy, lock] = useState(false),
    [ref, reference] = useState(""),
    [tick, reload] = useState(0),
    [uncertain, warn] = useState(false);
  useEffect(() => {
    let current = true;
    set(undefined);
    msg("");
    const result: Promise<ReviewedQueue> = api.reviewQueue
      ? api.reviewQueue(page, filter) : api.queue(page);
    result
      .then((d) => {
        if (current) {
          if (d.departments) setDepartments(d.departments);
          if (page > 1 && !d.items.length) go(page - 1);
          else set(d);
        }
      })
      .catch((e) => {
        if (current) msg(errorText(e));
      });
    return () => {
      current = false;
    };
  }, [api, page, tick, filter]);
  async function pay() {
    if (!target || busy || uncertain) return;
    const amount = Number(value);
    if (
      !Number.isSafeInteger(amount) ||
      amount < 1 ||
      amount > target.remaining_amount
    ) {
      msg("잔액 이내의 양의 정수를 입력하세요.");
      return;
    }
    const details = {method, paid_date: paidDate};
    if (api.confirmReviewed) {
      try { checkPaymentInput(details, target.approved_on); }
      catch (e) { msg(errorText(e)); return; }
    }
    lock(true);
    msg("");
    try {
      if (api.confirmReviewed) {
        const receipt = await api.confirmReviewed(target.id, amount, ref, details);
        if (receipt?.expenseId !== target.id || receipt.amount !== amount ||
            receipt.reference !== ref || receipt.method !== method || receipt.paid_date !== paidDate) {
          throw Error("지급 결과 불일치");
        }
      } else {
        await api.confirm(target.id, amount, ref);
      }
      select(undefined);
      reload((x) => x + 1);
    } catch (e) {
      msg(errorText(e) + " 처리 내역을 먼저 확인하세요.");
      warn(true);
      return;
    } finally {
      lock(false);
    }
    onPaid?.();
  }
  return (
    <section className={panel}>
      <h1 className="font-bold text-xl">지급 대기함</h1>
      {api.reviewQueue && (
        <ApprovalFilters disabled={!!target} departments={departments} value={filter}
          change={next => { setFilter(next); go(1); }} />
      )}
      {error && (
        <p role="alert" className="text-rose-700">
          {error}
        </p>
      )}
      {!data ? (
        error ? (
          <button className={button} onClick={() => reload((x) => x + 1)}>
            다시 조회
          </button>
        ) : (
          "조회 중…"
        )
      ) : (
        <>
          <div className="rounded-xl bg-indigo-800 text-white p-5">
            <div>미지급 {data.count}건 · 전체 잔액</div>
            <strong className="text-3xl">{won(data.remaining_total)}</strong>
          </div>
          {!data.count && <p>대기 중인 지급 건이 없습니다.</p>}
          {data.items.map((p) => (
            <article
              key={p.id}
              className="space-y-4 border rounded-xl border-slate-200 p-4"
            >
              <div className="flex flex-wrap gap-2">
                <b className="mr-auto">
                  {p.department_name} · {p.title}
                </b>
                {p.approved_on && <span>승인일 {p.approved_on}</span>}
                {canOpen?.(p) ? (
                  <a
                    className="underline"
                    href={"/approvals/" + p.approval_document_id + "/"}
                  >
                    결재 #{p.approval_document_id}
                  </a>
                ) : (
                  "결재 #" + p.approval_document_id
                )}
                <span className="text-indigo-700">
                  {p.status === "APPROVED" ? "승인" : "부분 지급"}
                </span>
              </div>
              <div className="grid sm:grid-cols-3 gap-2">
                {["승인액", "지급액", "잔액"].map((l, i) => (
                  <div key={l}>
                    {l}{" "}
                    <b>
                      {won(
                        [p.total_amount, p.paid_amount, p.remaining_amount][i],
                      )}
                    </b>
                  </div>
                ))}
              </div>
              {target?.id === p.id ? (
                <form
                  className="space-y-3"
                  onSubmit={(e) => {
                    e.preventDefault();
                    void pay();
                  }}
                >
                  <label>
                    이번 지급액 (원)
                    <input
                      className={input}
                      type="number"
                      required
                      min={1}
                      max={p.remaining_amount}
                      disabled={busy || uncertain}
                      value={value}
                      onChange={(e) => edit(e.target.value)}
                    />
                  </label>
                  {api.confirmReviewed && (
                    <div className="flex flex-wrap gap-2">
                      <label>지급 수단
                        <select required className={input} disabled={busy || uncertain}
                          value={method} onChange={e => setMethod(e.target.value)}>
                          <option value="">선택</option>
                          {methods.map(m => <option key={m}>{m}</option>)}
                        </select>
                      </label>
                      <label>지급일
                        <input required type="date" className={input} min={p.approved_on}
                          disabled={busy || uncertain} value={paidDate} onChange={e => setPaidDate(e.target.value)} />
                      </label>
                    </div>
                  )}
                  <p>확인 후 잔액 {won(p.remaining_amount - Number(value))}</p>
                  <small className="break-all">참조번호 {ref}</small>
                  <div className="flex flex-wrap gap-2">
                    <button className={primary} disabled={busy || uncertain}>
                      실제 지급 확인
                    </button>
                    {uncertain && (
                      <button
                        className={button}
                        type="button"
                        onClick={() => warn(false)}
                      >
                        내역에서 미처리 확인함
                      </button>
                    )}
                    <button
                      className={button}
                      type="button"
                      disabled={busy}
                      onClick={() => {
                        select(undefined);
                        reload((x) => x + 1);
                      }}
                    >
                      닫기
                    </button>
                  </div>
                </form>
              ) : (
                <button
                  disabled={!!target}
                  className={primary}
                  onClick={() => {
                    select(p);
                    setMethod("");
                    setPaidDate("");
                    edit(String(p.remaining_amount));
                    reference(crypto.randomUUID());
                    warn(false);
                  }}
                >
                  지급 확인
                </button>
              )}
            </article>
          ))}
          {data.count > 25 && (
            <div>
              <button
                className={button}
                disabled={page === 1 || !!target}
                onClick={() => go(page - 1)}
              >
                이전
              </button>{" "}
              {page}{" "}
              <button
                className={button}
                disabled={page * 25 >= data.count || !!target}
                onClick={() => go(page + 1)}
              >
                다음
              </button>
            </div>
          )}
        </>
      )}
    </section>
  );
}
