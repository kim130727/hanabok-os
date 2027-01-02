import React, { useState } from "react";
import { createRoot } from "react-dom/client";
import { loadExpenseReview } from "../src/agent/Review";
import { fixture, manual } from "./expense-fixture.mjs";
import ErpWorkspace from "../src/modules/erp/features/erp/ErpWorkspace";
import "../src/index.css";
import "../src/modules/erp/index.css";

async function mount() {
  const { ExpenseReview } = await loadExpenseReview();
  const f = fixture(),
    m = manual();
  const { budget, principal, session } = f;
  const counters = () =>
    JSON.stringify({
      ...m.counts,
      unchanged: JSON.stringify(m.ws) === JSON.stringify(m.before),
    });
  const original = session.submit.bind(session);
  session.submit = async (data) => {
    const result = await original(data);
    document.querySelector("#contract")!.textContent = JSON.stringify(
      result.status === "succeeded" ? result.output : result.status,
    );
    return result;
  };
  function Demo() {
    const [, render] = useState(0);
    function change(church: string, year: number, departmentId: number) {
      session.clear();
      principal.church = church;
      principal.epoch = String(Number(principal.epoch) + 1);
      const versionId = year === 2027 ? 7 : 8;
      Object.assign(budget, {
        church,
        year,
        departmentId,
        versionId,
        selectedVersionId: versionId,
      });
      for (const row of budget.lines)
        Object.assign(row, { church, year, departmentId, versionId });
      render((v) => v + 1);
    }
    return (
      <main className="erp-workspace mx-auto max-w-3xl p-3 space-y-4">
        <h1>합성 지출 검토 시험</h1>
        <div className="flex flex-wrap gap-3">
          <label>
            교회 선택
            <select
              value={principal.church}
              onChange={(e) =>
                change(e.target.value, budget.year, budget.departmentId)
              }
            >
              <option value="A">교회 A</option>
              <option value="B">교회 B</option>
            </select>
          </label>
          <label>
            회계연도
            <select
              value={budget.year}
              onChange={(e) =>
                change(
                  principal.church,
                  Number(e.target.value),
                  budget.departmentId,
                )
              }
            >
              <option>2027</option>
              <option>2028</option>
            </select>
          </label>
          <label>
            담당 부서
            <select
              value={budget.departmentId}
              onChange={(e) =>
                change(principal.church, budget.year, Number(e.target.value))
              }
            >
              <option value="3">교육부</option>
              <option value="4">예배부</option>
            </select>
          </label>
        </div>
        <ExpenseReview session={session} />
        <button
          onClick={() => {
            f.state.enabled = false;
            void f.run().then(() => render((v) => v + 1));
          }}
        >
          비활성 시험
        </button>
        <button
          onClick={() => {
            document.querySelector("#counts")!.textContent = counters();
          }}
        >
          기존 원장 대조
        </button>
        <span hidden id="counts" />
        <span hidden id="contract" />
        <details>
          <summary>기존 수동 ERP</summary>
          <ErpWorkspace apiRequest={m.request} />
        </details>
      </main>
    );
  }
  createRoot(document.getElementById("root")!).render(<Demo />);
}
if (
  import.meta.env.DEV &&
  ["localhost", "127.0.0.1"].includes(location.hostname)
)
  void mount();
