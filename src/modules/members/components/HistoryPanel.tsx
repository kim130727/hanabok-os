import { useEffect, useState } from "react";
import {
  correctHistory,
  historyTypes,
  historyColumns,
  type HistoryInput,
  type HistoryFilter,
  type HistoryType,
  type HistoryPage,
  type HistoryPort,
  type HistoryReview,
  type HistoryItem,
} from "../history";
import type { Query, Access } from "../configuration";

const labels: Record<string, string> = {
  PRESENT: "출석",
  ABSENT: "결석",
  LATE: "지각",
  EXCUSED: "사유결석",
  REGISTERED: "등록",
  IN_PROGRESS: "진행",
  COMPLETED: "수료",
  DONE: "완료",
};
export function HistoryPanel({
  api,
  query,
  access,
}: {
  api: HistoryPort;
  query: Query;
  access: Access;
}) {
  const options = (Object.keys(historyTypes) as HistoryType[]).filter((k) =>
    query.feature === "directory"
      ? access.grant.allowed.includes(k)
      : query.feature === k,
  );
  const [open, show] = useState(false),
    [choice, choose] = useState<HistoryType>();
  if (!options.length) return null;
  const kind = choice && options.includes(choice) ? choice : options[0];
  return (
    <details
      onToggle={(e) => {
        if (e.currentTarget === e.target) show(e.currentTarget.open);
      }}
    >
      <summary>
        {query.feature === "directory"
          ? "교적카드 이력"
          : historyTypes[kind] + " 이력"}
        {query.archive ? " · 보존 조회" : ""}
      </summary>
      {open && (
        <>
          {options.length > 1 && (
            <div className="hm-line">
              <select
                aria-label="이력 유형"
                value={kind}
                onChange={(e) => choose(e.target.value as HistoryType)}
              >
                {options.map((x) => (
                  <option key={x} value={x}>
                    {historyTypes[x]}
                  </option>
                ))}
              </select>
            </div>
          )}
          <Timeline
            key={kind + ":" + query.person + ":" + query.version}
            kind={kind}
            api={api}
            q={{ ...query, feature: kind }}
          />
        </>
      )}
    </details>
  );
}
function Timeline({
  api,
  kind,
  q,
}: {
  api: HistoryPort;
  kind: HistoryType;
  q: Query;
}) {
  const [filter, setFilter] = useState<HistoryFilter>({}),
    [page, set] = useState<HistoryPage>(),
    [message, report] = useState("");
  const [tick, refresh] = useState(0),
    [busy, wait] = useState(false);
  const [selected, select] = useState<HistoryItem>(),
    [value, change] = useState(""),
    [reason, explain] = useState("");
  const [manual, mode] = useState(false),
    [draft, edit] = useState<HistoryInput>({});
  const [file, pick] = useState<File>(),
    [system, source] = useState("sample"),
    [sheet, choose] = useState(1),
    [header, title] = useState(1);
  const [review, stage] = useState<HistoryReview>(),
    [offset, move] = useState(0),
    [stat, scroll] = useState(0);
  const { version, churchId, archive, person } = q;
  const update = () => {
    edit({});
    pick(undefined);
    change("");
    explain("");
    set(undefined);
    select(undefined);
    stage(undefined);
    refresh((x) => x + 1);
    scroll(0);
    report("");
  };
  useEffect(() => api.subscribe(update), [api]);
  useEffect(() => {
    let live = true;
    api
      .list({ version, churchId, archive, person, feature: kind }, filter)
      .then((x) => {
        if (live) set(x);
      })
      .catch(() => {
        if (live) {
          set(undefined);
          report("현재 권한과 설정을 확인하세요.");
        }
      });
    return () => {
      live = false;
    };
  }, [api, version, churchId, archive, person, kind, filter, tick]);
  const apply = (p: HistoryFilter) => {
    set(undefined);
    select(undefined);
    scroll(0);
    setFilter({ ...filter, page: 0, ...p });
  };
  async function run(fn: () => Promise<void>) {
    wait(true);
    report("");
    try {
      await fn();
    } catch (e) {
      report(
        e instanceof Error &&
          /^(409|후속|시트|제목|CSV|파일|정정|이력|원본|이 호스트)/.test(
            e.message,
          )
          ? e.message
          : "처리 실패 · 권한과 저장 공간을 확인하세요.",
      );
    } finally {
      wait(false);
    }
  }
  const care = kind === "counsel" || kind === "visit";
  const statuses =
    kind === "attendance"
      ? ["PRESENT", "ABSENT", "LATE", "EXCUSED"]
      : ["REGISTERED", "IN_PROGRESS", "COMPLETED", "DONE"];
  const index = filter.page ?? 0;
  const stats = Object.entries(page?.counts ?? {});
  const filters: [keyof HistoryFilter, string][] = [
    ["start", "조회 시작일"],
    ["end", "조회 종료일"],
    ["org", "조직 코드"],
    ["search", "이력 검색"],
  ];
  if (kind === "attendance")
    filters.push(["meeting", "모임"], ["session", "회차"]);
  if (kind === "education")
    filters.push(["course", "과정코드"], ["cohort", "기수"]);
  return (
    <fieldset className="hm-card" disabled={busy}>
      <div className="hm-grid">
        {filters.map(([key, name]) => (
          <label key={key}>
            {name}
            <input
              type={key === "start" || key === "end" ? "date" : "text"}
              value={filter[key] ?? ""}
              onChange={(e) => apply({ [key]: e.target.value })}
            />
          </label>
        ))}
        {!care && (
          <label>
            이력 상태
            <select
              value={filter.status ?? ""}
              onChange={(e) => apply({ status: e.target.value })}
            >
              <option value="">전체</option>
              {statuses.map((k) => (
                <option key={k} value={k}>
                  {labels[k]}
                </option>
              ))}
            </select>
          </label>
        )}
      </div>
      {page && (
        <>
          <h3>조회 결과 {page.total}건</h3>
          {kind === "attendance" && (
            <>
              <p>
                명시적 출석 {page.rate.present} / 기록 {page.rate.recorded} ·{" "}
                {page.rate.recorded
                  ? ((100 * page.rate.present) / page.rate.recorded).toFixed(
                      1,
                    ) + "%"
                  : "—"}
                {page.unmarked !== undefined &&
                  " · 미등록 " + page.unmarked + "명"}
              </p>
              {Object.entries(page.units).map(([k, r]) => (
                <span key={k} className="hm-badge">
                  {k} · {((100 * r.present) / r.recorded).toFixed(1)}%
                </span>
              ))}
            </>
          )}
          <details>
            <summary>기간별 집계</summary>
            {stats.slice(stat, stat + 10).map(([k, n]) => (
              <p key={k}>
                {(JSON.parse(k) as string[])
                  .map((x) => labels[x] ?? x)
                  .join(" · ")}{" "}
                — {n}건
              </p>
            ))}
            {stats.length > 10 && (
              <div className="hm-line">
                <button disabled={!stat} onClick={() => scroll(stat - 10)}>
                  이전 집계
                </button>
                <button
                  disabled={stat + 10 >= stats.length}
                  onClick={() => scroll(stat + 10)}
                >
                  다음 집계
                </button>
              </div>
            )}
          </details>
          {page.rows.map((r) => (
            <article key={r.id}>
              <p>
                <strong>
                  {r.date} {r.time} ·{" "}
                  {r.meeting ?? r.name ?? r.title ?? r.visitType}
                </strong>{" "}
                {r.session && r.session + "회차"} {r.cohort && r.cohort + "기"}{" "}
                {r.end} {r.status && labels[r.status]}
              </p>
              <small>
                교인 #{r.person} · {r.org} {r.unit} {r.household} · 담당{" "}
                {r.staff} {r.participants} {r.visibility}
              </small>
              {care && (
                <p>
                  {r.visitType} {r.body} {r.follow && "후속 " + r.follow}
                </p>
              )}
              {r.changes.map((c) => (
                <p key={c.at}>
                  {c.previous} → {c.next} · {c.reason} · {c.by}{" "}
                  {c.at.slice(0, 16)}
                </p>
              ))}
              {page.canWrite && api.amend && (
                <button
                  onClick={() => {
                    select(r);
                    change("");
                    explain("");
                  }}
                >
                  {care ? "담당자 변경" : "상태 정정"}
                </button>
              )}
              {selected?.id === r.id && (
                <div className="hm-line">
                  <select
                    aria-label="변경 값"
                    value={value}
                    onChange={(e) => change(e.target.value)}
                  >
                    <option value="">선택</option>
                    {(care ? ["P1", "P2"] : statuses).map((x) => (
                      <option key={x} value={x}>
                        {labels[x] ?? x}
                      </option>
                    ))}
                  </select>
                  <input
                    aria-label="정정 사유"
                    placeholder="정정 사유"
                    value={reason}
                    onChange={(e) => explain(e.target.value)}
                  />
                  <button
                    disabled={!value || !reason.trim()}
                    onClick={() =>
                      run(async () => {
                        await correctHistory(
                          api,
                          { ...q, person: undefined },
                          r,
                          value,
                          reason,
                        );
                        update();
                        report("이력 변경 완료");
                      })
                    }
                  >
                    정정 저장
                  </button>
                </div>
              )}
            </article>
          ))}
          {page.total > 20 && (
            <div className="hm-line">
              <button
                disabled={!index}
                onClick={() => apply({ page: index - 1 })}
              >
                이전 이력
              </button>
              {index + 1} / {Math.ceil(page.total / 20)}
              <button
                disabled={(index + 1) * 20 >= page.total}
                onClick={() => apply({ page: index + 1 })}
              >
                다음 이력
              </button>
            </div>
          )}
          {page.canImport && person === undefined && (
            <>
              <h3>{historyTypes[kind]} 등록·이관</h3>
              <label>
                <input
                  type="checkbox"
                  checked={manual}
                  onChange={(e) => {
                    mode(e.target.checked);
                    stage(undefined);
                    pick(undefined);
                    edit({});
                  }}
                />{" "}
                직접 입력
              </label>
              <p>합성 CSV·XLSX만 사용하세요. 실제 자료는 입력하지 마세요.</p>
              <div className="hm-grid">
                <label>
                  이력 원본 시스템
                  <input
                    value={system}
                    onChange={(e) => {
                      source(e.target.value);
                      stage(undefined);
                    }}
                  />
                </label>
                {manual ? (
                  (
                    [
                      "record",
                      "member",
                      "org",
                      "date",
                      "time",
                      "staff",
                      ...(kind === "attendance"
                        ? ["meeting", "session", "status"]
                        : kind === "education"
                          ? ["course", "name", "cohort", "end", "status"]
                          : [
                              ...(kind === "visit"
                                ? [
                                    "home",
                                    "visitType",
                                    "participants",
                                    "follow",
                                  ]
                                : []),
                              "visibility",
                              "title",
                              "body",
                            ]),
                    ] as (keyof HistoryInput)[]
                  ).map((k) => {
                    const list =
                      k === "status"
                        ? statuses
                        : k === "visibility"
                          ? ["PASTOR_ONLY", "ASSIGNED_ONLY", "MINISTRY_STAFF"]
                          : k === "staff"
                            ? ["P1", "P2", "L1"]
                            : undefined;
                    const attrs = {
                      value: draft[k] ?? "",
                      "aria-label": "입력 " + historyColumns[k],
                      onChange: (e: { target: { value: string } }) => {
                        stage(undefined);
                        edit({ ...draft, [k]: e.target.value });
                      },
                    };
                    return (
                      <label key={k}>
                        {historyColumns[k]}
                        {list ? (
                          <select {...attrs}>
                            <option value="">선택</option>
                            {list.map((x) => (
                              <option key={x} value={x}>
                                {labels[x] ?? x}
                              </option>
                            ))}
                          </select>
                        ) : (
                          <input
                            {...attrs}
                            autoComplete="off"
                            type={
                              ["date", "end", "follow"].includes(k)
                                ? "date"
                                : k === "time"
                                  ? "time"
                                  : "text"
                            }
                          />
                        )}
                      </label>
                    );
                  })
                ) : (
                  <>
                    <label>
                      이력 파일
                      <input
                        type="file"
                        accept=".xlsx,.csv"
                        onChange={(e) => {
                          pick(e.target.files?.[0]);
                          stage(undefined);
                          report("");
                          e.target.value = "";
                        }}
                      />
                    </label>
                    <label>
                      이력 시트 번호
                      <input
                        type="number"
                        min="1"
                        value={sheet}
                        onChange={(e) => {
                          choose(+e.target.value);
                          stage(undefined);
                        }}
                      />
                    </label>
                    <label>
                      이력 제목 행
                      <input
                        type="number"
                        min="1"
                        value={header}
                        onChange={(e) => {
                          title(+e.target.value);
                          stage(undefined);
                        }}
                      />
                    </label>
                  </>
                )}
              </div>
              <button
                disabled={!manual && !file}
                onClick={() =>
                  run(async () => {
                    stage(undefined);
                    move(0);
                    stage(
                      await api.review(q, manual ? [draft] : file!, {
                        system,
                        sheet,
                        header,
                      }),
                    );
                  })
                }
              >
                이력 사전 검사
              </button>
              {review && (
                <>
                  <p>
                    {review.sheets.join(" · ")} 원본 {review.total} · 신규{" "}
                    {review.added} · 동일 {review.same} · 제한 보관{" "}
                    {review.sealed} · 오류 {review.errors.length}
                  </p>
                  {review.errors.slice(offset, offset + 10).map((e, i) => (
                    <p key={i}>
                      {e.line}행 · {e.message}
                    </p>
                  ))}
                  {review.errors.length > 10 && (
                    <>
                      <button
                        disabled={!offset}
                        onClick={() => move(offset - 10)}
                      >
                        이전 문제
                      </button>
                      <button
                        disabled={offset + 10 >= review.errors.length}
                        onClick={() => move(offset + 10)}
                      >
                        다음 문제
                      </button>
                    </>
                  )}
                  <button
                    disabled={!review.added || !!review.errors.length}
                    onClick={() =>
                      run(async () => {
                        const result = await api.apply(q, review.token);
                        if (
                          !result?.id ||
                          result.id !== review.token ||
                          result.added !== review.added ||
                          result.sealed !== review.sealed
                        )
                          throw Error();
                        update();
                        report("이력 " + result.added + "건 저장 완료");
                      })
                    }
                  >
                    이력 반영 승인
                  </button>
                </>
              )}
              {page.batches.slice(-5).map((id) => (
                <div key={id} className="hm-line">
                  {id.slice(0, 8)}{" "}
                  <button
                    onClick={() => {
                      if (window.confirm("이 배치를 취소할까요?"))
                        run(async () => {
                          await api.undo(q, id);
                          update();
                        });
                    }}
                  >
                    이력 배치 취소
                  </button>
                </div>
              ))}
            </>
          )}
        </>
      )}
      {message && <p role="status">{message}</p>}
    </fieldset>
  );
}
