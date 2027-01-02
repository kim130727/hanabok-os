import { useEffect, useState } from "react";
import {
  columns,
  relationKinds,
  localDate,
  type RelationPort,
  type Review,
  type Snapshot,
  type Filter,
  type Input,
  type Kind,
} from "../relations";
import type { Access, Query } from "../configuration";

const inputs: Record<Kind, (keyof Input)[]> = {
  family: ["member", "home", "head", "relation"],
  seat: ["member", "org", "role", "title"],
  org: ["org", "name", "category", "parent", "path"],
  profile: ["member", "position", "status"],
  code: ["org", "category", "name"],
  stop: [],
};
const terms: Record<string, string> = {
  home: "세대 ID",
  org: "조직 코드",
  member: "성도 ID",
  head: "세대주 ID",
  previous: "이전 기록 ID",
  ref: "기록 ID",
};
function initial(): Input {
  return { kind: "seat", from: localDate() };
}
export function RelationsPanel({
  api,
  q,
  a,
  person,
  refresh,
  revision,
}: {
  revision: number;
  api: RelationPort;
  q: Query;
  a: Access;
  person?: number;
  refresh: () => void;
}) {
  const [open, toggle] = useState(false),
    [filter, change] = useState<Filter>({ date: localDate() });
  const [snapshot, set] = useState<Snapshot>(),
    [tick, reload] = useState(0),
    [note, report] = useState("");
  const [file, pick] = useState<File>(),
    [sheet, choose] = useState(1),
    [system, source] = useState("sample"),
    [header, title] = useState(1);
  const [input, edit] = useState<Input>(initial),
    [review, show] = useState<Review>(),
    [busy, lock] = useState(false);
  const [remaining, slide] = useState(0);
  const [page, go] = useState(0),
    [errorPage, next] = useState(0);
  const { version, churchId } = q;
  const family = a.grant.allowed.includes("family"),
    org =
      a.grant.allowed.includes("group") ||
      a.grant.allowed.includes("department");
  const manage =
    !!a.management && a.grant.create && a.grant.edit && a.grant.scope === "all";
  const display = (category?: string) =>
    category === "목장" ? a.term : category;
  const patch = (v: Partial<Filter>) => {
    set(undefined);
    change({ ...filter, ...v });
    go(0);
  };
  useEffect(() => {
    if (!open || !filter.date) return;
    let current = true;
    api
      .view({ churchId, version, feature: "directory" }, filter)
      .then((r) => {
        if (current) {
          set(r);
          slide(0);
        }
      })
      .catch(() => {
        if (current) report("기준일과 권한을 확인하세요.");
      });
    return () => {
      current = false;
    };
  }, [api, churchId, version, tick, filter, open, revision]);
  function invalidate() {
    show(undefined);
    report("");
    next(0);
  }
  function updated(message: string) {
    invalidate();
    report(message);
    go(0);
    reload((v) => v + 1);
    refresh();
  }
  async function run(f: () => Promise<void>) {
    lock(true);
    report("");
    try {
      await f();
    } catch (e) {
      report(
        e instanceof Error &&
          /^(409|후속|관계|시트|제목|원본|기간|파일)/.test(e.message)
          ? e.message
          : "권한, 입력 형식과 저장 공간을 확인하세요.",
      );
    } finally {
      lock(false);
    }
  }
  const names = new Map(snapshot?.people.map((p) => [p.id, p.name]));
  const selected = snapshot?.people.find((p) => p.id === person);
  const house = snapshot?.items.find(
    (x) => x.member === person && x.active && x.home,
  )?.home;
  const members =
    snapshot?.people.filter(
      (p) =>
        !selected ||
        p.id === person ||
        (house &&
          snapshot.items.some(
            (i) => i.active && i.member === p.id && i.home === house,
          )),
    ) ?? [];
  const entries = new Map<number, Snapshot["items"]>();
  for (const row of snapshot?.items ?? []) {
    const id = row.member!;
    if (!entries.has(id)) entries.set(id, []);
    entries.get(id)!.push(row);
  }
  const kind = input.kind as Kind;
  return (
    <details
      onToggle={(e) => {
        if (e.target === e.currentTarget) toggle(e.currentTarget.open);
      }}
    >
      <summary>관계·소속 이력</summary>
      {open && (
        <>
          <div className="hm-grid">
            <label>
              기준일
              <input
                type="date"
                value={filter.date}
                onChange={(e) => patch({ date: e.target.value })}
              />
            </label>
            <label>
              교인 상태
              <input
                value={filter.status ?? ""}
                placeholder="ACTIVE"
                onChange={(e) => patch({ status: e.target.value })}
              />
            </label>
            {a.fields.position !== "hidden" && (
              <label>
                직분 필터
                <input
                  value={filter.position ?? ""}
                  onChange={(e) => patch({ position: e.target.value })}
                />
              </label>
            )}
            {family && (
              <label>
                세대별 조회
                <select
                  value={filter.home ?? ""}
                  onChange={(e) => patch({ home: e.target.value })}
                >
                  <option value="">전체</option>
                  {snapshot?.households.map((h) => (
                    <option key={h.id} value={h.id}>
                      {h.id} {h.source} · {h.count}명
                    </option>
                  ))}
                </select>
              </label>
            )}
            {org && (
              <label>
                {a.term}·부서별 조회
                <select
                  value={filter.organization ?? ""}
                  onChange={(e) => patch({ organization: e.target.value })}
                >
                  <option value="">전체</option>
                  {snapshot?.units.map((u) => (
                    <option key={u.id} value={u.id}>
                      {display(u.category)} · {u.name} ({u.id}) {u.source}{" "}
                      {u.ref} · {u.count}명
                    </option>
                  ))}
                </select>
              </label>
            )}
          </div>
          {org && (
            <label>
              <input
                type="checkbox"
                checked={!!filter.unassigned}
                onChange={(e) => patch({ unassigned: e.target.checked })}
              />{" "}
              미배정만
            </label>
          )}
          {snapshot && (
            <>
              <h3>
                {selected ? "교적카드 · " + selected.name : "관계 명부"} ·{" "}
                {members.length}명
              </h3>
              {members.slice(page * 10, page * 10 + 10).map((p) => (
                <article key={p.id}>
                  <strong>
                    {p.name} · {p.status}{" "}
                    {p.position && " · 직분 " + p.position}
                  </strong>
                  {p.source && (
                    <small>
                      {" "}
                      #{p.id} · {p.system} / {p.source}
                    </small>
                  )}
                  {(entries.get(p.id) ?? [])
                    .sort((x, y) => y.from.localeCompare(x.from))
                    .map((x) => (
                      <p key={x.id}>
                        <b>
                          {x.active
                            ? "기준일 소속"
                            : x.from > filter.date
                              ? "예정"
                              : "과거"}
                        </b>{" "}
                        ·{" "}
                        {x.home
                          ? x.home + " · 세대주 " + (names.get(x.head!) ?? "—")
                          : display(x.category) +
                            " " +
                            x.path +
                            " (" +
                            x.organization +
                            ")"}{" "}
                        · {x.role} {x.title} · {x.from} ~ {x.until ?? "계속"}{" "}
                        {x.ref && (
                          <small>
                            {" "}
                            · {x.ref} {x.reason} · {x.by} {x.at?.slice(0, 16)}
                          </small>
                        )}
                      </p>
                    ))}
                </article>
              ))}
              {members.length > 10 && (
                <div className="hm-line">
                  <button disabled={!page} onClick={() => go(page - 1)}>
                    이전 교인
                  </button>
                  <button
                    disabled={(page + 1) * 10 >= members.length}
                    onClick={() => go(page + 1)}
                  >
                    다음 교인
                  </button>
                </div>
              )}
              {manage && snapshot.unresolved.length > 0 && (
                <details>
                  <summary>원본 미연결 {snapshot.unresolved.length}건</summary>
                  {snapshot.unresolved
                    .slice(remaining * 10, remaining * 10 + 10)
                    .map((x) => (
                      <p key={x.member + x.kind}>
                        #{x.member} ·{" "}
                        {x.kind === "family"
                          ? "세대"
                          : x.kind === "organization"
                            ? a.term
                            : "부서"}
                      </p>
                    ))}
                  <button
                    disabled={!remaining}
                    onClick={() => slide(remaining - 1)}
                  >
                    이전 미연결
                  </button>
                  <button
                    disabled={
                      (remaining + 1) * 10 >= snapshot.unresolved.length
                    }
                    onClick={() => slide(remaining + 1)}
                  >
                    다음 미연결
                  </button>
                </details>
              )}
            </>
          )}
          {manage && (
            <fieldset disabled={busy}>
              <h3>관계 등록·이관</h3>
              <p>
                원본 시스템과 성도 ID를 명부와 동일하게 입력하세요. 직접 등록한
                교인은 @local과 내부 번호를 사용합니다. 조직 분류는 목장, 부서,
                위원회, 사역팀 중 하나를 입력합니다.
              </p>
              <p>
                합성 자료 전용 · 종료일 당일부터 집계에서 제외합니다. 기존 기록
                변경은 새 기록 ID와 이전 기록 ID를 함께 지정하세요.
              </p>
              <div className="hm-grid">
                <label>
                  관계 원본 시스템
                  <input
                    value={system}
                    onChange={(e) => {
                      source(e.target.value);
                      invalidate();
                    }}
                  />
                </label>
                <label>
                  관계 파일
                  <input
                    type="file"
                    accept=".csv,.xlsx"
                    onChange={(e) => {
                      pick(e.target.files?.[0]);
                      choose(1);
                      invalidate();
                      e.target.value = "";
                    }}
                  />
                </label>
                {file && (
                  <>
                    <label>
                      관계 시트 번호
                      <input
                        type="number"
                        min="1"
                        value={sheet}
                        onChange={(e) => {
                          choose(+e.target.value);
                          invalidate();
                        }}
                      />
                    </label>
                    <label>
                      관계 제목 행
                      <input
                        type="number"
                        min="1"
                        value={header}
                        onChange={(e) => {
                          title(+e.target.value);
                          invalidate();
                        }}
                      />
                    </label>
                    <button
                      onClick={() => {
                        pick(undefined);
                        invalidate();
                      }}
                    >
                      직접 입력으로
                    </button>
                  </>
                )}
                {!file && (
                  <>
                    <label>
                      관계 유형
                      <select
                        value={kind}
                        onChange={(e) => {
                          invalidate();
                          edit({ ...initial(), kind: e.target.value });
                        }}
                      >
                        {Object.entries(relationKinds).map(([k, v]) => (
                          <option key={k} value={k}>
                            {v}
                          </option>
                        ))}
                      </select>
                    </label>
                    {(
                      [
                        "ref",
                        ...inputs[kind],
                        "from",
                        ...(kind === "stop" ? [] : ["until"]),
                        "previous",
                        "reason",
                      ] as (keyof Input)[]
                    ).map((k) => (
                      <label key={k}>
                        {terms[k] ?? columns[k]}
                        <input
                          aria-label={"관계 " + columns[k]}
                          type={k === "from" || k === "until" ? "date" : "text"}
                          value={input[k] ?? ""}
                          onChange={(e) => {
                            invalidate();
                            edit({ ...input, [k]: e.target.value });
                          }}
                        />
                      </label>
                    ))}
                  </>
                )}
              </div>
              <div className="hm-line">
                <button
                  onClick={() =>
                    run(async () => {
                      invalidate();
                      show(
                        await api.preview(q, file ?? [input], {
                          system,
                          sheet,
                          header,
                        }),
                      );
                    })
                  }
                >
                  관계 사전 검사
                </button>
                {review && (
                  <button
                    className="hm-btn-primary"
                    disabled={!review.added || !!review.issues.length}
                    onClick={() =>
                      run(async () => {
                        const r = await api.apply(q, review.token);
                        if (
                          !r?.id ||
                          r.id !== review.token ||
                          r.added !== review.added
                        )
                          throw Error();
                        edit(initial());
                        updated("관계 " + r.added + "건 저장 완료");
                      })
                    }
                  >
                    관계 반영 승인
                  </button>
                )}
              </div>
              {review && (
                <>
                  <p>
                    {review.sheets.join(" / ")} · 원본 {review.total} · 신규{" "}
                    {review.added} · 동일 {review.same} · 오류{" "}
                    {review.issues.length}
                  </p>
                  {review.issues
                    .slice(errorPage * 10, errorPage * 10 + 10)
                    .map((x, i) => (
                      <p key={i}>
                        {x.line}행 {x.ref} · {x.reason}
                      </p>
                    ))}
                  {review.issues.length > 10 && (
                    <div className="hm-line">
                      <button
                        disabled={!errorPage}
                        onClick={() => next(errorPage - 1)}
                      >
                        이전 오류
                      </button>
                      <button
                        disabled={(errorPage + 1) * 10 >= review.issues.length}
                        onClick={() => next(errorPage + 1)}
                      >
                        다음 오류
                      </button>
                    </div>
                  )}
                </>
              )}
              {snapshot?.batches
                .slice(-5)
                .reverse()
                .map((b) => (
                  <div className="hm-line" key={b.id}>
                    {b.at.slice(0, 16)} · {b.id.slice(0, 8)} · {b.count}건{" "}
                    {b.reverted ? (
                      "취소됨"
                    ) : (
                      <button
                        onClick={() => {
                          if (window.confirm("관계 배치를 취소할까요?"))
                            run(async () => {
                              await api.undo(q, b.id);
                              updated("관계 취소 완료");
                            });
                        }}
                      >
                        관계 배치 취소
                      </button>
                    )}
                  </div>
                ))}
            </fieldset>
          )}
          {note && <p role="status">{note}</p>}
        </>
      )}
    </details>
  );
}
