import { useState } from "react";
import type { BusinessExecutor, TrustedContext } from "./executor";
import type { Name, Registration } from "./contract";

// The shell supplies a fresh authenticated context on policy/session changes.
// Write commands are only offered on an explicit, host-prepared review.
export function ToolMenu({
  executor,
  context,
  open,
}: {
  executor: BusinessExecutor;
  context: TrustedContext;
  open: (name: Name) => void;
}) {
  return (
    <nav aria-label="업무 도구">
      {executor
        .list(context)
        .filter((t) => !t.requiresConfirmation)
        .map((t) => (
          <button
            key={t.name}
            type="button"
            onClick={() => {
              if (executor.list(context).some((x) => x.name === t.name))
                open(t.name);
            }}
          >
            {t.name}
          </button>
        ))}
    </nav>
  );
}
export function ImportReview({
  executor,
  context,
  review,
  submit,
}: {
  executor: BusinessExecutor;
  context: TrustedContext;
  review: ReturnType<BusinessExecutor["review"]>;
  submit: (c: Registration) => Promise<void>;
}) {
  const [done, setDone] = useState(false);
  const [error, setError] = useState(false);
  const s = review.summary;
  if (
    !review.belongsTo(context) ||
    !executor.list(context).some((t) => t.requiresConfirmation)
  )
    return null;
  return (
    <section aria-label="교적 등록 검토">
      <h3>
        {s.church} · {s.batchId} ({s.batchVersion})
      </h3>
      <p>
        신규 {s.selected.length}건 · {s.selected.join(", ")}
      </p>
      <p>
        제외 {s.excluded.length}건 · {s.excluded.join(", ")}
      </p>
      <button
        type="button"
        disabled={done}
        onClick={async () => {
          setDone(true);
          try {
            await submit(review.confirm());
          } catch {
            setError(true);
          }
        }}
      >
        선택 행 등록 승인
      </button>
      {error && <p role="alert">작업 상태와 권한을 다시 확인하세요.</p>}
    </section>
  );
}

// Kept out of the manual shell and the registration review path.
export const loadOfficeReview = () => import("./OfficeReview");

export const loadExpenseReview = () => import("./ExpenseReview");
