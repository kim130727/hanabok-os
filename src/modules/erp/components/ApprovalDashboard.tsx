import { useEffect, useState } from "react";
import { ApprovalListCard } from "./ApprovalListCard";
import {
  status,
  errorText,
  type Detail,
  type Operation,
} from "../eapproval/api";
import { panel, primary } from "../eapproval/common";
export function ApprovalDashboard({ api }: { api: Operation }) {
  const [docs, set] = useState<Detail[]>([]),
    [error, msg] = useState("");
  const [refresh, reload] = useState(0);
  useEffect(() => {
    let live = true;
    void api<Detail[]>("list")
      .then((r) => {
        if (live) set(r);
      })
      .catch((e) => {
        if (live) msg(errorText(e));
      });
    return () => {
      live = false;
    };
  }, [api, refresh]);
  async function act(id: number, op: "approve" | "reject") {
    const comment = prompt(op === "approve" ? "결재 의견 (선택)" : "반려 사유");
    if (comment === null) return;
    try {
      await api(op, { id, comment, rev: docs.find((d) => d.id === id)?.rev });
      msg("");
      reload((x) => x + 1);
    } catch (e) {
      msg(errorText(e));
    }
  }
  return (
    <div className={panel}>
      <div className="flex flex-wrap gap-3 items-center">
        <h1 className="text-xl font-bold mr-auto">전자결재</h1>
        <a className={primary} href="/approvals/new/">
          새 기안
        </a>
        <a className={primary} href="/expense/">
          새 지출결의서
        </a>
      </div>
      {error && <p role="alert">{error}</p>}
      <div className="grid sm:grid-cols-2 gap-3">
        {[
          ["결재 대기", docs.filter((d) => d.pending)],
          ["내 기안 문서", docs.filter((d) => d.owner)],
          ["수신/열람", docs.filter((d) => d.received)],
          [
            "완료 / 반려",
            docs.filter((d) => ["COMPLETED", "REJECTED"].includes(d.status)),
          ],
        ].map(([title, items], i) => (
          <ApprovalListCard
            key={i}
            title={String(title) + " (" + items.length + ")"}
            items={(items as Detail[]).map((d) => ({
              ...d,
              status_label: status[d.status],
            }))}
            showActions={!i}
            onAction={act}
          />
        ))}
      </div>
      <a className="underline" href="/approvals/docs/">
        결재함 전체 보기
      </a>
    </div>
  );
}
