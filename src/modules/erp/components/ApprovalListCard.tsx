import type { ApprovalSummaryItem } from "../workspace";
export function ApprovalListCard({
  title,
  items,
  showActions = false,
  onAction,
}: {
  title: string;
  items: ApprovalSummaryItem[];
  showActions?: boolean;
  onAction?: (
    approvalId: number,
    action: "approve" | "reject",
  ) => Promise<void>;
}) {
  return (
    <div className="approval-list rounded-xl border border-slate-200 p-4">
      <h3 className="font-semibold text-sm text-slate-800 mb-3">{title}</h3>
      {items.length === 0 ? (
        <p className="text-xs text-slate-400 py-4 text-center">
          문서가 없습니다.
        </p>
      ) : (
        <ul className="divide-y divide-slate-100">
          {items.map((item) => (
            <li
              key={item.id}
              className="py-2 flex items-center justify-between gap-2 text-sm"
            >
              <a
                href={item.detail_url || `/approvals/${item.id}/`}
                className="truncate hover:text-indigo-600"
              >
                {item.title}
              </a>
              <div className="flex items-center gap-1.5 shrink-0">
                {showActions && onAction ? (
                  <>
                    <button
                      onClick={() => void onAction(item.id, "approve")}
                      className="px-2 py-1 rounded bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold cursor-pointer"
                    >
                      승인
                    </button>
                    <button
                      onClick={() => void onAction(item.id, "reject")}
                      className="px-2 py-1 rounded bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-xs font-semibold cursor-pointer"
                    >
                      반려
                    </button>
                  </>
                ) : (
                  <span className="text-xs text-slate-500">
                    {item.status_label}
                  </span>
                )}
              </div>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
