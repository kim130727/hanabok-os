import { useEffect, useRef, useState } from "react";
import { won } from "../modules/erp/expenseAmounts";
import type { ExpenseSession } from "./expenseSession";

type Selection = NonNullable<ReturnType<ExpenseSession["selection"]>>;
const empty = () => ({ id: crypto.randomUUID(), line: "", amount: "" });
export function ExpenseReview({ session }: { session: ExpenseSession }) {
  const budget = session.selection();
  return budget ? (
    <Editor key={budget.viewId} session={session} budget={budget} />
  ) : null;
}
function Editor({
  session,
  budget,
}: {
  session: ExpenseSession;
  budget: Selection;
}) {
  const [title, setTitle] = useState("");
  const [rows, setRows] = useState(() => [empty()]);
  const [message, setMessage] = useState("");
  const [busy, setBusy] = useState(false);
  const [ready, setReady] = useState(false);
  const pending = useRef(false),
    active = useRef(true);
  useEffect(() => {
    active.current = true;
    return () => {
      active.current = false;
      session.clear();
    };
  }, [session]);
  const verified = ready ? session.reviewed() : undefined;
  function invalidate() {
    session.clear();
    setReady(false);
    setMessage(ready ? "변경한 내용을 다시 검토하세요." : "");
  }
  function update(index: number, patch: { amount?: string; line?: string }) {
    invalidate();
    setRows(rows.map((row, i) => (i === index ? { ...row, ...patch } : row)));
  }
  function cancel() {
    invalidate();
    setTitle("");
    setRows([empty()]);
    setMessage("미저장 검토를 취소했습니다.");
  }
  async function review() {
    if (pending.current) return;
    invalidate();
    if (!title.trim()) return setMessage("지출 제목을 입력하세요.");
    const lines: { budgetLineId: number; amountKrw: number }[] = [];
    for (const [index, row] of rows.entries()) {
      if (!row.line)
        return setMessage(index + 1 + "행 지출 과목을 선택하세요.");
      if (lines.some((l) => l.budgetLineId === Number(row.line)))
        return setMessage(
          index + 1 + "행 과목이 중복됩니다. 과목을 다시 선택하세요.",
        );
      try {
        lines.push({
          budgetLineId: Number(row.line),
          amountKrw: won(row.amount),
        });
      } catch {
        return setMessage(
          index + 1 + "행 금액을 원 단위 양의 정수로 입력하세요.",
        );
      }
    }
    pending.current = true;
    setBusy(true);
    try {
      const result = await session.submit({
        budgetVersionId: budget.versionId,
        departmentId: budget.departmentId,
        title,
        lines,
      });
      if (!active.current) return;
      if (result.status !== "succeeded") {
        setMessage(
          result.status === "failed" && result.error === "INVALID_INPUT"
            ? "과목과 금액 합계를 확인하세요."
            : "권한과 최신 예산을 확인하고 다시 검토하세요.",
        );
        return;
      }
      const a = session.reviewed();
      if (
        !a ||
        a.totalKrw !== result.output.totalKrw ||
        a.lineCount !== result.output.lineCount
      ) {
        setMessage("예산이 변경되었습니다. 다시 검토하세요.");
        return;
      }
      setReady(true);
    } catch {
      if (active.current) setMessage("제목과 과목별 금액을 확인하세요.");
    } finally {
      pending.current = false;
      if (active.current) setBusy(false);
    }
  }
  const field =
    "min-w-0 w-full rounded-md border border-slate-300 px-3 py-2 bg-white";
  return (
    <section
      aria-label="지출 미리보기"
      className="hb-finance-card min-w-0 space-y-3 rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-800"
    >
      <div className="flex flex-wrap items-center justify-between gap-2">
        <h2 className="font-semibold text-base">지출 양식 검토</h2>
        <span className="rounded bg-amber-50 px-2 py-1 text-amber-900">
          미저장
        </span>
      </div>
      <p>
        {budget.year} 회계연도 · 예산 버전 {budget.versionId} ·{" "}
        {budget.department}
      </p>
      <fieldset disabled={busy} className="min-w-0 space-y-3">
        <label className="block">
          지출 제목
          <input
            className={field}
            value={title}
            maxLength={120}
            onChange={(e) => {
              invalidate();
              setTitle(e.target.value);
            }}
          />
        </label>
        {rows.map((r, i) => (
          <div
            key={r.id}
            className="grid min-w-0 grid-cols-1 gap-2 sm:grid-cols-[1fr_1fr_auto] items-end"
          >
            <label className="min-w-0">
              {i + 1}행 지출 과목
              <select
                className={field}
                value={r.line}
                onChange={(e) => update(i, { line: e.target.value })}
              >
                <option value="">선택</option>
                {budget.lines.map((l) => (
                  <option key={l.id} value={l.id}>
                    {l.name}
                  </option>
                ))}
              </select>
            </label>
            <label className="min-w-0">
              {i + 1}행 금액(원)
              <input
                className={field}
                value={r.amount}
                inputMode="numeric"
                onChange={(e) => update(i, { amount: e.target.value })}
              />
            </label>
            <button
              type="button"
              className="rounded border px-3 py-2 disabled:opacity-40"
              disabled={rows.length === 1}
              onClick={() => {
                invalidate();
                setRows(rows.filter((x) => x.id !== r.id));
              }}
              aria-label={i + 1 + "행 삭제"}
            >
              삭제
            </button>
          </div>
        ))}
        <div className="flex flex-wrap gap-2">
          <button
            type="button"
            disabled={rows.length >= 100}
            onClick={() => {
              invalidate();
              setRows([...rows, empty()]);
            }}
            className="rounded border px-3 py-2"
          >
            항목 추가
          </button>
          <button
            type="button"
            onClick={review}
            className="rounded bg-indigo-700 px-3 py-2 text-white"
          >
            {busy ? "검토 중" : "합계 검토"}
          </button>
          <button type="button" onClick={cancel} className="px-3 py-2">
            검토 취소
          </button>
        </div>
      </fieldset>
      {message && (
        <p role="alert" className="text-amber-800">
          {message}
        </p>
      )}
      {verified ? (
        <div className="rounded-lg bg-indigo-50 p-3 break-all">
          <strong>{verified.form.title}</strong>
          {verified.form.lines.map((l) => (
            <p key={l.budget_line_id}>
              {budget.lines.find((x) => x.id === l.budget_line_id)?.name} ·{" "}
              {l.amount.toLocaleString("ko-KR")}원
            </p>
          ))}
          <output className="font-semibold text-indigo-900">
            {verified.lineCount}개 항목 · 합계{" "}
            {verified.totalKrw.toLocaleString("ko-KR")}원 · 미저장
          </output>
        </div>
      ) : (
        <p>{rows.length}개 항목 · 검토 후 합계를 표시합니다.</p>
      )}
      <p className="text-xs text-slate-600">
        이 화면에서는 지출을 저장하거나 결재·지급을 요청하지 않습니다.
      </p>
    </section>
  );
}
