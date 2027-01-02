import { cycles } from "./financeDates";
import { useEffect, useState } from "react";
import { button, input, primary } from "./eapproval/common";
import { save, errorText } from "./eapproval/api";
import type { RequestApi } from "./workspace";
import type { BudgetLineItem } from "./features/erp/ErpWorkspace";
export async function exportReport(lines: BudgetLineItem[], xlsx: boolean) {
  const rows = [
    [
      "방향",
      "분류",
      "항목",
      "금액",
      "산정 근거",
      "예약",
      "집행",
      "가용",
      "부서",
      "코드",
    ],
    ...lines.map((l) => [
      l.direction === "EXPENSE" ? "지출" : "수입",
      l.category_name,
      l.item_name,
      l.amount,
      l.basis_note,
      l.reserved_amount,
      l.executed_amount,
      l.available_amount,
      l.department_name,
      l.item_code,
    ]),
  ];
  if (!xlsx) {
    const quote = (v: unknown) => {
      const t = String(v ?? "");
      return (
        '"' +
        (typeof v === "string" && /^\s*[=+@-]|^[\t\r\n]/.test(t) ? "'" : "") +
        t.replaceAll('"', '""') +
        '"'
      );
    };
    save(
      new Blob([
        "\ufeff" + rows.map((r) => r.map(quote).join(",")).join("\r\n"),
      ]),
      "예산집행.csv",
    );
    return;
  }
  const { Workbook } = (await import("exceljs")).default;
  const wb = new Workbook();
  const sheet = wb.addWorksheet("예산집행");
  sheet.addRows(rows);
  sheet.columns.forEach((c) => (c.width = 19));
  sheet.getRow(1).font = { bold: true };
  sheet.views = [{ state: "frozen", ySplit: 1 }];
  save(new Blob([await wb.xlsx.writeBuffer()]), "예산집행.xlsx");
}
type Props = {
  extendedTerms?: boolean;
  batchYear?: number;
  clearBatch: () => void;
  api: RequestApi;
  finance: boolean;
  done: (version?: number) => Promise<void>;
  tab: string;
  lines: BudgetLineItem[];
  draft?: { id: number; title: string; fiscal_year: number };
  batch?: number;
};
type Choice = { id: number; name: string };
type Field = [
  string,
  string,
  (Choice[] | "text" | "date" | "number" | "type" | "signed" | "cycle" | "end")?,
];
type Task = [string, string, Field[], ((x: any) => object)?];
const empty = {
  item_name: "",
  category_name: "",
  direction: "EXPENSE",
  amount: "",
  basis_note: "",
  issue: false,
  row: 0,
};
const prefix = "/api/v1/erp/";
export function Tools({
  extendedTerms,
  batchYear,
  draft,
  clearBatch,
  tab,
  api,
  finance,
  done,
  lines,
  batch,
}: Props) {
  const [options, set] = useState<Record<string, Choice[]>>({}),
    [notice, msg] = useState(""),
    [busy, lock] = useState(false),
    [rows, edit] = useState([empty]),
    [version, refresh] = useState(0);
  const [editing, modify] = useState(false);
  const [source, select] = useState<number>();
  const today = new Date().toLocaleDateString("sv-SE", {
    timeZone: "Asia/Seoul",
  });
  useEffect(() => {
    let current = true;
    msg("");
    if (!finance) return;
    async function read() {
      if (tab === "budget" && batch) {
        const result = await api<{ rows: any[] }>(
          prefix + "budget-imports/" + batch + "/",
        );
        if (!current) return;
        modify(false);
        select(batch);
        edit(
          result.rows
            .filter((r) => !r.is_subtotal)
            .map((r) => ({
              ...empty,
              item_name: r.item_name,
              category_name: r.category_name,
              direction: r.direction,
              amount: String(r.stored_amount ?? ""),
              basis_note: r.basis_note || "",
              issue: r.has_formula_error && !r.resolved,
              row: r.id,
            })),
        );
        msg("가져온 항목을 검토하고 예산안을 저장하세요. 소계는 제외됩니다.");
      }
      const paths: Record<string, string[]> = {
        accounting: ["accounts", "journal-entries", "bank-reconciliations"],
        recurring: ["recurring"],
        donations: ["funds"],
      };
      const choices: Record<string, Choice[]> = {};
      for (const path of paths[tab] || []) {
        const list = Object.values(
          await api<Record<string, any[]>>(prefix + path + "/"),
        )[0];
        choices[path] = list.map((r) => ({
          id: r.id,
          name:
            r.name ||
            r.title ||
            (r.entry_no || r.external_key) +
              " · " +
              (r.description || r.counterparty) +
              " " +
              (r.total_debit ?? r.amount) +
              "원 " +
              r.status_label,
        }));
      }
      if (current) set(choices);
    }
    void read().catch((e) => msg(errorText(e)));
    return () => {
      current = false;
    };
  }, [tab, finance, version, batch]);
  if (!finance) return null;
  async function post(route: string, payload: object) {
    return api<{ version?: { id: number }; occurrence?: {occurrence_date:string}; schedule?:{id:number} }>(prefix + route + "/", {
      method: "POST",
      body: JSON.stringify(payload),
    });
  }
  async function run(fn: () => Promise<void>) {
    if (busy) return;
    lock(true);
    msg("");
    try {
      await fn();
      msg("저장했습니다.");
    } catch (e) {
      msg(errorText(e));
    } finally {
      lock(false);
    }
  }
  const amount: Field = ["amount", "금액", "number"],
    name: Field = ["name", "명칭"],
    code: Field = ["code", "코드"];
  const acc = options.accounts || [],
    journal = options["journal-entries"] || [];
  const tasks: Record<string, Task[]> = {
    recurring: [
      [
        "정기지출 등록",
        "recurring",
        [
          ["title", "건명"],
          ["vendor_name", "거래처"],
          [
            "budget_item_id",
            "예산 항목",
            lines
              .filter((l) => l.direction === "EXPENSE")
              .map((l) => ({ id: l.item_id ?? l.id, name: l.item_name })),
          ],
          ["expected_amount", extendedTerms ? "회차 금액" : "월 금액", "number"],
          ["start_date", "시작일", "date"],
          ...(extendedTerms ? [
            ["cycle", "반복 주기", "cycle"],
            ["end_date", "종료일 (선택)", "end"],
          ] as Field[] : []),
        ],
      ],
      [
        "예정 건 생성",
        "recurring/:id/generate",
        [
          ["id", "일정", options.recurring || []],
          ["occurrence_date", "예정일", "date"],
        ],
      ],
    ],
    donations: [
      [
        "기금 등록",
        "funds",
        [code, name, ["opening_balance", "기초 잔액", "number"]],
      ],
      [
        "헌금 기록",
        "donations",
        [
          ["donated_date", "헌금일", "date"],
          ["donor_label", "헌금자 또는 무명"],
          ["fund_id", "지정 기금", options.funds || []],
          amount,
        ],
        (x) => ({
          ...x,
          is_anonymous: x.donor_label === "무명",
          allocations: [{ fund_id: x.fund_id, amount: x.amount }],
        }),
      ],
    ],
    accounting: [
      ["계정 등록", "accounts", [code, name, ["account_type", "유형", "type"]]],
      [
        "분개 확정",
        "journal-entries",
        [
          ["entry_date", "전표일", "date"],
          ["description", "적요"],
          ["dr", "차변", acc],
          ["cr", "대변", acc],
          amount,
        ],
        (x) => ({
          year: +x.entry_date.slice(0, 4),
          entry_date: x.entry_date,
          description: x.description,
          lines: [
            { account_id: x.dr, debit: x.amount, credit: 0 },
            { account_id: x.cr, credit: x.amount, debit: 0 },
          ],
        }),
      ],
      [
        "역분개",
        "journal-entries/:id/reverse",
        [
          ["id", "원전표", journal],
          ["reason", "사유"],
        ],
      ],
      [
        "은행 거래 등록",
        "bank-reconciliations",
        [
          ["external_key", "거래번호"],
          ["tx_date", "거래일", "date"],
          ["counterparty", "거래처"],
          ["amount", "입금 + / 출금 −", "signed"],
        ],
      ],
      [
        "거래 대사",
        "bank-reconciliations",
        [
          [
            "bank_transaction_id",
            "은행 거래",
            options["bank-reconciliations"] || [],
          ],
          ["journal_entry_id", "전표", journal],
        ],
      ],
    ],
  };
  return (
    <div className="space-y-3 text-sm">
      {tab === "budget" && (
        <details open={!!source} className="rounded-xl bg-slate-50 p-3">
          <summary className="cursor-pointer font-bold text-indigo-800">
            예산안 편성 · 가져온 항목 검토
          </summary>
          <form
            key={String(editing) + ":" + (source ?? "")}
            className="space-y-2 mt-3"
            onSubmit={(e) => {
              e.preventDefault();
              const data = new FormData(e.currentTarget);
              void run(async () => {
                if (!rows.length || rows.some((r) => r.issue))
                  throw Error("오류 행을 확인하거나 제거하세요.");
                const result = await post("budgets", {
                  version_id: editing ? draft?.id : undefined,
                  title: data.get("title"),
                  year: Number(data.get("year")),
                  source_import_batch_id: source,
                  lines: rows.map((r) => ({
                    ...r,
                    amount: r.amount === "" ? null : Number(r.amount),
                  })),
                });
                if (!result.version?.id) throw Error("저장된 예산안 ID를 확인하세요.");
                modify(false);
                select(undefined);
                clearBatch();
                edit([empty]);
                await done(result.version?.id);
              });
            }}
          >
            {draft && !source && (
              <button
                className={button}
                type="button"
                onClick={() => {
                  modify(!editing);
                  edit(
                    editing
                      ? [empty]
                      : lines.map((l) => ({
                          ...empty,
                          item_name: l.item_name,
                          category_name: l.category_name,
                          direction: l.direction,
                          amount: String(l.amount ?? ""),
                          basis_note: l.basis_note,
                        })),
                  );
                }}
              >
                {editing ? "새 예산안으로 전환" : "선택한 초안 금액 수정"}
              </button>
            )}
            <div className="flex gap-2">
              <input
                aria-label="회계연도"
                type="number"
                min="2000"
                name="year"
                required
                readOnly={editing || !!source}
                defaultValue={editing ? draft?.fiscal_year : source ? batchYear : today.slice(0, 4)}
                className={input}
              />
              <input
                required
                name="title"
                readOnly={editing}
                defaultValue={editing ? draft?.title : ""}
                placeholder="예산안 제목"
                className={input}
              />
            </div>
            {rows.map((r, i) => {
              const update = (patch: Partial<typeof empty>) =>
                edit(rows.map((v, j) => (j === i ? { ...v, ...patch } : v)));
              return (
                <div key={i} className="grid sm:grid-cols-6 gap-2">
                  <select
                    disabled={editing}
                    aria-label="방향"
                    className={input}
                    value={r.direction}
                    onChange={(e) => update({ direction: e.target.value })}
                  >
                    <option value="EXPENSE">지출</option>
                    <option value="INCOME">수입</option>
                  </select>
                  {(
                    [
                      ["category_name", "분류"],
                      ["item_name", "항목"],
                      ["amount", "금액 · 미편성 가능"],
                      ["basis_note", "산정 근거"],
                    ] as const
                  ).map(([k, l]) => (
                    <input
                      key={k}
                      className={input}
                      readOnly={
                        editing && (k === "category_name" || k === "item_name")
                      }
                      placeholder={l}
                      value={r[k]}
                      required={k === "item_name"}
                      type={k === "amount" ? "number" : "text"}
                      min={0}
                      onChange={(e) => update({ [k]: e.target.value })}
                    />
                  ))}
                  <button
                    type="button"
                    disabled={r.issue || editing}
                    className={button}
                    onClick={() => edit(rows.filter((_, j) => j !== i))}
                  >
                    행 삭제
                  </button>
                  {r.issue && (
                    <button
                      type="button"
                      className={button + " text-rose-700 sm:col-span-6"}
                      onClick={() => {
                        const note = prompt(
                          "수식 오류 검토 사유를 입력하세요.",
                        );
                        if (note)
                          void run(async () => {
                            await post(
                              "budget-imports/" + source + "/resolve",
                              { row_id: r.row, resolution_note: note },
                            );
                            update({ issue: false });
                          });
                      }}
                    >
                      수식 오류 · 금액 검토 후 사유 기록
                    </button>
                  )}
                </div>
              );
            })}
            <button
              type="button"
              className={button}
              disabled={editing}
              onClick={() => edit([...rows, empty])}
            >
              과목 추가
            </button>{" "}
            <button disabled={busy} className={primary}>
              예산안 저장
            </button>
          </form>
        </details>
      )}
      <div className="flex flex-wrap gap-2">
        {tasks[tab]?.filter(([,route])=>!extendedTerms || route!=="donations").map(([title, route, fields, transform]) => (
          <details
            key={title}
            className="rounded-xl bg-slate-50 p-3 open:w-full"
          >
            <summary className="cursor-pointer font-semibold text-indigo-800">
              {title}
            </summary>
            <form
              className="mt-3 flex flex-wrap items-end gap-2"
              onSubmit={(e) => {
                e.preventDefault();
                const form = e.currentTarget,
                  data = new FormData(form),
                  x: any = {};
                for (const [k, , kind] of fields)
                  x[k] =
                    Array.isArray(kind) ||
                    kind === "number" ||
                    kind === "signed"
                      ? Number(data.get(k))
                      : data.get(k);
                void run(async () => {
                  if (x.end_date === "") x.end_date = null;
                  const result = await post(
                    route.replace(":id", x.id),
                    transform ? transform(x) : x,
                  );
                  if (extendedTerms && route === "recurring" && !result?.schedule?.id)
                    throw Error("등록된 계약 ID를 확인할 수 없습니다.");
                  if (extendedTerms && route === "recurring/:id/generate" &&
                      result?.occurrence?.occurrence_date !== x.occurrence_date)
                    throw Error("생성된 회차를 확인할 수 없습니다.");
                  form.reset();
                  refresh((n) => n + 1);
                  await done();
                });
              }}
            >
              {fields.map(([k, label, kind]) => (
                <label key={k} className="min-w-0 max-w-full">
                  {label}
                  {Array.isArray(kind) ? (
                    <select className={input} required name={k}>
                      <option value="">선택</option>
                      {kind.map((o) => (
                        <option key={o.id} value={o.id}>
                          {o.name}
                        </option>
                      ))}
                    </select>
                  ) : kind === "cycle" ? (
                    <select className={input} name={k} required defaultValue="MONTHLY">
                      {Object.entries(cycles).map(([key,label]) => <option key={key} value={key}>{label}</option>)}
                    </select>
                  ) : kind === "type" ? (
                    <select className={input} name={k}>
                      {Object.entries({
                        ASSET: "자산",
                        LIABILITY: "부채",
                        EQUITY: "순자산",
                        REVENUE: "수입",
                        EXPENSE: "지출",
                      }).map(([v, l]) => (
                        <option value={v} key={v}>
                          {l}
                        </option>
                      ))}
                    </select>
                  ) : (
                    <input
                      required={kind !== "end"}
                      className={input}
                      type={kind === "end" ? "date" : kind === "signed" ? "number" : kind || "text"}
                      name={k}
                      min={kind === "number" ? 0 : undefined}
                      defaultValue={kind === "date" ? today : undefined}
                    />
                  )}
                </label>
              ))}
              <button className={primary} disabled={busy}>
                저장
              </button>
            </form>
          </details>
        ))}
      </div>
      {notice && <p role="status">{notice}</p>}
    </div>
  );
}
