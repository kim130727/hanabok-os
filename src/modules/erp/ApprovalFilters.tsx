import { input } from "./eapproval/common";
import { checkFilter, type ReviewFilter } from "./paymentReview";

export function ApprovalFilters({value, change, departments, disabled}: {
  value: ReviewFilter; change: (next: ReviewFilter) => void; departments: string[]; disabled?: boolean;
}) {
  let error = "";
  try { checkFilter(value); } catch { error = "승인일 범위를 확인하세요."; }
  return (
    <fieldset disabled={disabled} className="flex flex-wrap items-end gap-2 text-sm">
      <label>승인일 시작
        <input className={input} type="date" value={value.from}
          onChange={e => change({...value, from:e.target.value})} />
      </label>
      <label>승인일 종료
        <input className={input} type="date" value={value.to}
          onChange={e => change({...value, to:e.target.value})} />
      </label>
      <label>부서
        <select className={input} value={value.department}
          onChange={e => change({...value, department:e.target.value})}>
          <option value="">전체 부서</option>
          {departments.map(name => <option key={name} value={name}>{name}</option>)}
        </select>
      </label>
      {error && <p role="alert">{error}</p>}
    </fieldset>
  );
}
