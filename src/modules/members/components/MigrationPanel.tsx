import { useEffect, useState } from "react";
import type { Query } from "../configuration";
import {
  confirmReceipt,
  kinds,
  targets,
  type Options,
  type Scan,
  type Target,
  type MigrationPort,
  type EventSummary,
} from "../migration";

const defaults: Options = {
  system: "sample",
  sheet: 1,
  header: 1,
  start: 2,
  history: false,
  encoding: "auto",
};
export function MigrationPanel({
  api,
  q,
  refresh,
}: {
  api: MigrationPort;
  q: Query;
  refresh: () => void;
}) {
  const [file, pick] = useState<File>(),
    [options, set] = useState(defaults),
    [scan, show] = useState<Scan>();
  const [selected, select] = useState<number[]>([]),
    [message, say] = useState(""),
    [busy, lock] = useState(false);
  const [sheets, choose] = useState<string[]>([]),
    [page, go] = useState(0),
    [errorsOnly, filter] = useState(false);
  const [history, log] = useState<EventSummary[]>([]),
    [held, retain] = useState<number[]>([]);
  const [links, link] = useState<{ line: number; memberId: number }[]>([]),
    [offset, move] = useState(0);
  const [opened, open] = useState(false);
  const { churchId, version } = q;
  useEffect(() => {
    if (!opened) return;
    let live = true;
    api
      .log({ churchId, version, feature: "directory" })
      .then((x) => {
        if (live) log(x);
      })
      .catch(() => {
        if (live) say("이력 조회 실패");
      });
    return () => {
      live = false;
    };
  }, [api, churchId, version, opened]);
  function clear() {
    link([]);
    move(0);
    show(undefined);
    select([]);
    say("");
    go(0);
  }
  function update(delta: Partial<Options>) {
    clear();
    set({ ...options, mapping: undefined, ...delta });
  }
  async function run(action: () => Promise<void>) {
    lock(true);
    say("");
    try {
      await action();
    } catch (e) {
      say(
        e instanceof Error &&
          /^(409|시트|제목|지원|손상|후속|파일|CSV|열 |원본 시스템|반영|배치|승인|매핑)/.test(
            e.message,
          )
          ? e.message
          : "처리 실패 · 권한, 파일과 저장 공간을 확인하세요.",
      );
    } finally {
      lock(false);
    }
  }
  async function inspect(f: File, o: Options) {
    clear();
    filter(false);
    const x = await api.scan(q, f, o);
    choose(x.sheets);
    show(x);
  }
  async function cancel(id: string) {
    const event = await api.cancel(q, id);
    if (event.id !== id || !["cancelled", "reverted"].includes(event.state))
      throw Error();
    clear();
    say(event.state === "cancelled" ? "검사 배치 취소" : "반영 취소 완료");
    refresh();
    log(await api.log(q));
  }
  const rows =
    scan?.rows.filter(
      (x) => !errorsOnly || x.issues.length || x.kind === "hold",
    ) ?? [];
  const pending =
    scan?.rows.filter((x) => x.kind === "hold").map((x) => x.line) ?? [];
  return (
    <details onToggle={(e) => open(e.currentTarget.open)}>
      <summary>CSV · XLSX 이관</summary>
      <fieldset disabled={busy}>
        <p>
          합성 자료 전용 · 이 브라우저에 저장됩니다. 실제 교인 자료는 입력하지
          마세요.
        </p>
        <div className="hm-grid">
          <label>
            원본 시스템
            <input
              value={options.system}
              onChange={(e) => update({ system: e.target.value })}
            />
          </label>
          <label>
            CSV 인코딩
            <select
              value={options.encoding}
              onChange={(e) =>
                update({ encoding: e.target.value as Options["encoding"] })
              }
            >
              <option value="auto">자동</option>
              <option value="utf-8">UTF-8</option>
              <option value="euc-kr">CP949 / EUC-KR</option>
            </select>
          </label>
          <label>
            합성 파일
            <input
              type="file"
              accept=".csv,.xlsx"
              onChange={(e) => {
                const f = e.target.files?.[0];
                pick(f);
                choose([]);
                clear();
                const next = {
                  ...options,
                  sheet: 1,
                  mapping: undefined,
                  only: undefined,
                };
                set(next);
                if (f) run(() => inspect(f, next));
              }}
            />
          </label>
          <label>
            시트
            <select
              aria-label="시트 선택"
              value={options.sheet}
              onChange={(e) => update({ sheet: +e.target.value })}
            >
              {sheets.map((v, i) => (
                <option key={v} value={i + 1}>
                  {v}
                </option>
              ))}
            </select>
          </label>
          <label>
            제목 행
            <input
              type="number"
              min="1"
              value={options.header}
              onChange={(e) =>
                update({ header: +e.target.value, start: +e.target.value + 1 })
              }
            />
          </label>
          <label>
            자료 시작 행
            <input
              type="number"
              min="2"
              value={options.start}
              onChange={(e) => update({ start: +e.target.value })}
            />
          </label>
        </div>
        <div className="hm-line">
          <label>
            <input
              type="checkbox"
              checked={options.history}
              onChange={(e) => update({ history: e.target.checked })}
            />{" "}
            이력 검사 전용
          </label>
          <button
            disabled={!file}
            onClick={() =>
              file && run(() => inspect(file, { ...options, only: undefined }))
            }
          >
            사전 검사
          </button>
          {held.length > 0 && (
            <button
              disabled={!file}
              onClick={() =>
                file && run(() => inspect(file, { ...options, only: held }))
              }
            >
              같은 행 번호 보류분 재검사 ({held.length})
            </button>
          )}
        </div>
        {scan && (
          <>
            <h3>
              {scan.sheet} · 열 매핑 {scan.reused && "· 저장값 적용"}
            </h3>
            <div className="hm-grid">
              {scan.headers.map((name, i) => (
                <label key={i}>
                  {i + 1}. {name || "빈 제목"}
                  <select
                    aria-label={i + 1 + "열 매핑"}
                    value={scan.mapping[i]}
                    onChange={(e) => {
                      const mapping = scan.mapping.slice();
                      mapping[i] = e.target.value as Target;
                      const next = { ...options, mapping };
                      set(next);
                      if (file) run(() => inspect(file, next));
                    }}
                  >
                    {Object.entries(targets).map(([k, v]) => (
                      <option key={k} value={k}>
                        {v}
                      </option>
                    ))}
                  </select>
                </label>
              ))}
            </div>
            <div className="hm-line">
              <button
                disabled={!!scan.warnings.length}
                onClick={() =>
                  run(async () => {
                    await api.remember(q, scan.id);
                    say("교회 매핑 저장 완료");
                  })
                }
              >
                매핑 저장
              </button>
              {pending.length > 0 && (
                <button onClick={() => retain(pending)}>
                  보류 행 번호 기억
                </button>
              )}
            </div>
            {scan.warnings.map((x, i) => (
              <p key={i} role="alert">
                {x}
              </p>
            ))}
            <p>
              {Object.entries(scan.stats)
                .map(([k, n]) => k + " " + n)
                .join(" · ")}
            </p>
            <p>
              {Object.entries(scan.summary)
                .map(([k, n]) => kinds[k as keyof typeof kinds] + " " + n)
                .join(" · ")}{" "}
              · 반영 가능 {scan.summary.create + scan.summary.change}건
            </p>
            <div className="hm-line">
              <button
                onClick={() =>
                  select(
                    scan.rows
                      .filter((r) => r.kind === "create")
                      .map((r) => r.line),
                  )
                }
              >
                신규만 전체 선택
              </button>
              <button onClick={() => select([])}>선택 해제</button>
              <label>
                <input
                  type="checkbox"
                  checked={errorsOnly}
                  onChange={(e) => {
                    filter(e.target.checked);
                    go(0);
                  }}
                />{" "}
                확인 필요만
              </label>
            </div>
            {rows.slice(page * 10, page * 10 + 10).map((r) => (
              <div key={r.line} className="hm-line">
                {(r.kind === "create" || r.kind === "change") && (
                  <input
                    aria-label={r.line + "행 선택"}
                    type="checkbox"
                    checked={selected.includes(r.line)}
                    onChange={(e) =>
                      select(
                        e.target.checked
                          ? [...selected, r.line]
                          : selected.filter((n) => n !== r.line),
                      )
                    }
                  />
                )}
                <strong>
                  {r.line}행 · {kinds[r.kind]}
                </strong>
                {r.issues.map((issue, i) => (
                  <span key={i}>
                    {issue.column}열 {issue.reason}
                  </span>
                ))}{" "}
                {r.diff.join(" / ")}
              </div>
            ))}
            <div className="hm-line">
              <button disabled={!page} onClick={() => go(page - 1)}>
                이전
              </button>
              {page + 1} / {Math.max(1, Math.ceil(rows.length / 10))}
              <button
                disabled={(page + 1) * 10 >= rows.length}
                onClick={() => go(page + 1)}
              >
                다음
              </button>
              <button
                className="hm-btn-primary"
                disabled={!selected.length}
                onClick={() =>
                  run(async () => {
                    const result = confirmReceipt(
                      await api.approve(q, scan.id, selected),
                      scan,
                      selected,
                    );
                    clear();
                    refresh();
                    say(
                      "신규 " +
                        result.created +
                        " · 변경 " +
                        result.updated +
                        " · 실패 " +
                        result.failed +
                        " · 보류 " +
                        result.held +
                        " · 건너뜀 " +
                        result.skipped,
                    );
                    log(await api.log(q));
                  })
                }
              >
                선택 {selected.length}건 반영 승인
              </button>
              <button onClick={() => run(() => cancel(scan.id))}>
                검사 취소
              </button>
            </div>
          </>
        )}
        {busy && <p>처리 중…</p>}
        {message && <p role="status">{message}</p>}
        <h3>배치 이력</h3>
        {history
          .slice(-10)
          .reverse()
          .map((e, i) => (
            <div className="hm-line" key={i}>
              {e.at.slice(0, 16)} · {e.system} · {e.sheet} · {e.id.slice(0, 8)}{" "}
              · {e.created} / {e.updated}
              {e.state === "applied" && (
                <button
                  onClick={() =>
                    run(async () => {
                      link(await api.links(q, e.id));
                      move(0);
                    })
                  }
                >
                  행 대응표
                </button>
              )}
              {e.state === "applied" ? (
                <button
                  onClick={() => {
                    if (window.confirm("이 배치에서 반영한 자료만 되돌릴까요?"))
                      run(() => cancel(e.id));
                  }}
                >
                  반영 취소
                </button>
              ) : e.state === "cancelled" ? (
                "검사 취소"
              ) : (
                "반영 취소됨"
              )}
            </div>
          ))}
        {links.length > 0 && (
          <div className="hm-line">
            {links.slice(offset, offset + 10).map((x) => (
              <span key={x.line}>
                {x.line}행 → #{x.memberId}
              </span>
            ))}
            <button disabled={!offset} onClick={() => move(offset - 10)}>
              이전 대응
            </button>
            <button
              disabled={offset + 10 >= links.length}
              onClick={() => move(offset + 10)}
            >
              다음 대응
            </button>
          </div>
        )}
        <button
          onClick={() => {
            if (
              window.confirm(
                "현재 교회의 합성 명부·설정·배치 기록을 초기화할까요?",
              )
            )
              run(async () => {
                await api.reset(q);
                clear();
                refresh();
              });
          }}
        >
          이 교회 합성 자료 초기화
        </button>
      </fieldset>
    </details>
  );
}
