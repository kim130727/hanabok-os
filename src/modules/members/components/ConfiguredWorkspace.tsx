import { HistoryPanel } from "./HistoryPanel";
import { RelationsPanel } from "./RelationsPanel";
import { MigrationPanel } from "./MigrationPanel";
import { useEffect, useState, useRef } from "react";
import { Settings2, Users, Archive } from "lucide-react";
import {
  features,
  fields,
  roles,
  type Role,
  type Rule,
  type Feature,
  type Field,
  type Settings,
  type ChurchPort,
  type Query,
  type Row,
  type Access,
  type Data,
} from "../configuration";
import { checkedBatch, checkedApply } from "../importBatch";
import type { ImportBatch } from "../contracts/workspace";

const modules = Object.keys(features) as Feature[],
  keys = Object.keys(fields) as Field[];
const roleKeys = Object.keys(roles) as Role[];
const modes = { enabled: "사용", archive: "기록 보존", off: "미사용" };
const rules = {
  required: "필수",
  optional: "선택",
  hidden: "숨김",
  readonly: "읽기 전용",
  detail: "상세에서만",
};
const scopes = {
  all: "전체",
  assigned: "담당 조직",
  self: "본인",
  none: "없음",
};
const label = (k: Feature | Field, s: { term: string }) =>
  k === "group"
    ? s.term
    : k in features
      ? features[k as Feature]
      : fields[k as Field];
const fail = (e: unknown) =>
  e instanceof Error &&
  /^(409|설정|기본|필수|기능|역할|입력|교인번호|조직 ID|허용되지 않은|검사 결과)/.test(
    e.message,
  )
    ? e.message
    : "요청을 처리하지 못했습니다. 권한과 입력을 확인하세요.";

export function ConfiguredWorkspace({ port }: { port: ChurchPort }) {
  const [access, set] = useState<Access>();
  const [error, report] = useState(false);
  const [reload, retry] = useState(0);
  const [tab, setTab] = useState(""),
    [person, focus] = useState<number>();
  function select(next: string, id?: number) {
    focus(id);
    setTab(next);
  }
  const [changed, mark] = useState(false);
  useEffect(() => {
    let live = true;
    report(false);
    set(undefined);
    mark(false);
    const unsubscribe = port.subscribe(() => {
      if (live) {
        if (tab === "settings") mark(true);
        else retry((x) => x + 1);
      }
    });
    port
      .load()
      .then((a) => {
        if (live) {
          if (
            a?.churchId === port.churchId &&
            a.version > 0 &&
            Array.isArray(a.menus)
          )
            set(a);
          else report(true);
        }
      })
      .catch(() => {
        if (live) report(true);
      });
    return () => {
      live = false;
      unsubscribe();
    };
  }, [port, reload, tab]);
  if (!access)
    return (
      <div className="hanabok-members">
        {error ? (
          <button onClick={() => retry((x) => x + 1)}>
            설정 조회 실패 · 재시도
          </button>
        ) : (
          "허용 설정 확인 중…"
        )}
      </div>
    );
  const a = access;
  const links = [
    ...a.menus,
    ...a.archives.map((k) => "archive:" + k),
    ...(a.management ? ["settings"] : []),
  ];
  const active =
    links.includes(tab) || a.cards.includes(tab as Feature) ? tab : links[0];
  const archive = active?.startsWith("archive:");
  const feature = active?.replace("archive:", "") as Feature;
  const done = () => {
    select("");
    retry((x) => x + 1);
  };
  return (
    <section className="hanabok-members hm-config">
      <header className="hm-line">
        <Users size={20} />
        <h2>{a.title}</h2>
        <span className="hm-badge">설정 v{a.version}</span>
      </header>
      <nav className="hm-line" aria-label="교적 업무">
        {links.map((k) => (
          <button key={k} aria-pressed={active === k} onClick={() => select(k)}>
            {k === "settings" ? (
              <>
                <Settings2 size={15} /> 교회 설정
              </>
            ) : k.startsWith("archive:") ? (
              <>
                <Archive size={15} /> {label(k.slice(8) as Feature, a)} 보존
                기록
              </>
            ) : (
              label(k as Feature, a)
            )}
          </button>
        ))}
      </nav>
      {!active ? (
        <p>배정된 업무가 없습니다.</p>
      ) : active === "settings" && a.management ? (
        <Manager
          port={port}
          admin={a.management}
          changed={changed}
          done={done}
        />
      ) : (
        <Records
          key={active + a.version}
          port={port}
          access={a}
          feature={feature}
          archive={archive}
          person={person}
          select={select}
        />
      )}
    </section>
  );
}

type Impact = Awaited<ReturnType<ChurchPort["preview"]>>;
function Manager({
  port,
  admin,
  changed,
  done,
}: {
  port: ChurchPort;
  admin: NonNullable<Access["management"]>;
  changed: boolean;
  done: () => void;
}) {
  const original = admin.config;
  const [s, set] = useState(original),
    [role, choose] = useState<Role>("clerk");
  const [impact, preview] = useState<Impact>(),
    [message, report] = useState(""),
    [busy, lock] = useState(false);
  const [version, restore] = useState(0);
  const g = s.grants[role],
    max = admin.limits[role];
  function patch(v: Partial<Settings>) {
    set({ ...s, ...v });
    preview(undefined);
    report("");
  }
  const grant = (v: Partial<typeof g>) =>
    patch({ grants: { ...s.grants, [role]: { ...g, ...v } } });
  const flip = <T,>(arr: T[], v: T) =>
    arr.includes(v) ? arr.filter((x) => x !== v) : [...arr, v];
  async function run(kind: "preview" | "save" | "restore") {
    lock(true);
    report("");
    try {
      if (kind === "preview") preview(await port.preview(s));
      else {
        const result =
          kind === "save"
            ? await port.save(s)
            : await port.restore(version, s.version);
        if (result.churchId !== s.churchId || result.version <= s.version)
          throw Error();
        done();
      }
    } catch (e) {
      report(fail(e));
    } finally {
      lock(false);
    }
  }
  const names = (v: Settings) =>
    modules
      .filter(
        (k) =>
          !(
            (k === "group" || k === "department") &&
            (v.fields[k] === "hidden" || v.grants[role].hidden.includes(k))
          ) &&
          v.modules[k] === "enabled" &&
          v.grants[role].scope !== "none" &&
          v.grants[role].allowed.includes(k) &&
          !v.cardOnly.includes(k),
      )
      .map((k) => label(k, v))
      .join(" · ") || "없음";
  return (
    <fieldset disabled={busy} className="hm-card">
      <h3>기본 설정</h3>
      <div className="hm-grid">
        {(
          [
            ["title", "교회 이름"],
            ["term", "소그룹 명칭"],
            ["leader", "담당자 명칭"],
          ] as const
        ).map(([k, text]) => (
          <label key={k}>
            {text}
            <input
              value={s[k]}
              onChange={(e) => patch({ [k]: e.target.value })}
            />
          </label>
        ))}
        <label>
          모임 분류 (쉼표)
          <input
            value={s.categories.join(",")}
            onChange={(e) =>
              patch({
                categories: e.target.value.split(",").map((x) => x.trim()),
              })
            }
          />
        </label>
      </div>
      <h3>기능과 메뉴</h3>
      <div className="hm-grid">
        {modules.slice(1).map((k) => (
          <div key={k}>
            <label>
              {label(k, s)}
              <select
                aria-label={features[k] + " 상태"}
                value={s.modules[k]}
                onChange={(e) =>
                  patch({ modules: { ...s.modules, [k]: e.target.value } })
                }
              >
                {Object.entries(modes).map(([v, t]) => (
                  <option key={v} value={v}>
                    {t}
                  </option>
                ))}
              </select>
            </label>
            {s.modules[k] === "enabled" && (
              <label>
                <input
                  type="checkbox"
                  checked={s.cardOnly.includes(k)}
                  onChange={() => patch({ cardOnly: flip(s.cardOnly, k) })}
                />{" "}
                카드에서만
              </label>
            )}
          </div>
        ))}
      </div>
      <h3>명부 항목</h3>
      <div className="hm-grid">
        {keys.map((k) => (
          <label key={k}>
            {label(k, s)}
            <select
              disabled={k === "name"}
              aria-label={fields[k] + " 규칙"}
              value={s.fields[k]}
              onChange={(e) =>
                patch({ fields: { ...s.fields, [k]: e.target.value as Rule } })
              }
            >
              {Object.entries(rules).map(([v, t]) => (
                <option value={v} key={v}>
                  {t}
                </option>
              ))}
            </select>
          </label>
        ))}
      </div>
      <h3>역할별 권한</h3>
      <div className="hm-line">
        <select
          aria-label="권한 설정 역할"
          value={role}
          onChange={(e) => choose(e.target.value as Role)}
        >
          {roleKeys.map((r) => (
            <option key={r} value={r}>
              {roles[r]}
            </option>
          ))}
        </select>
        <select
          aria-label="조회 범위"
          value={g.scope}
          onChange={(e) =>
            grant({
              scope: e.target.value as typeof g.scope,
              organization: g.organization ?? "G1",
              ...(e.target.value === "all"
                ? {}
                : { create: false, export: false }),
            })
          }
        >
          {Object.entries(scopes)
            .filter(
              ([k]) =>
                k === "none" ||
                k === max.scope ||
                (max.scope === "all" && k === "assigned"),
            )
            .map(([v, t]) => (
              <option key={v} value={v}>
                {t}
              </option>
            ))}
        </select>
        {g.scope === "assigned" && (
          <>
            <input
              aria-label="담당 조직"
              placeholder="G1, D1 또는 조직 ID"
              value={g.organization ?? ""}
              onChange={(e) => grant({ organization: e.target.value })}
            />
          </>
        )}
        {(["create", "edit", "export"] as const).map((k, i) => (
          <label key={k}>
            <input
              type="checkbox"
              checked={g[k]}
              disabled={!max[k] || (k !== "edit" && g.scope !== "all")}
              onChange={() => grant({ [k]: !g[k] })}
            />
            {["등록", "수정", "내보내기"][i]}
          </label>
        ))}
      </div>
      <div className="hm-line">
        허용 업무{" "}
        {max.allowed.map((k) => (
          <label key={k}>
            <input
              type="checkbox"
              checked={g.allowed.includes(k)}
              onChange={() => grant({ allowed: flip(g.allowed, k) })}
            />
            {label(k, s)}
          </label>
        ))}
      </div>
      <div className="hm-line">
        추가 숨김{" "}
        {keys.slice(1).map((k) => (
          <label key={k}>
            <input
              type="checkbox"
              checked={g.hidden.includes(k)}
              disabled={max.hidden.includes(k)}
              onChange={() => grant({ hidden: flip(g.hidden, k) })}
            />
            {label(k, s)}
          </label>
        ))}
      </div>
      <h3>{roles[role]} 화면 비교</h3>
      <p>
        {original.title} · {names(original)} → {s.title} · {names(s)}
      </p>
      {impact && (
        <div role="status">
          누락 필수값{" "}
          {Object.entries(impact.missing)
            .map(([k, n]) => label(k as Field, s) + " " + n + "건")
            .join(", ")}{" "}
          / 영향 기록{" "}
          {Object.entries(impact.affected)
            .map(([k, n]) => label(k as Feature, s) + " " + n + "건")
            .join(", ") || "없음"}
        </div>
      )}
      <div className="hm-line">
        <button onClick={() => run("preview")}>변경 미리보기</button>
        <button
          className="hm-btn-primary"
          disabled={!impact || changed}
          onClick={() => run("save")}
        >
          설정 저장
        </button>
      </div>
      <h3>설정 이력</h3>
      <div className="hm-line">
        <select
          value={version}
          aria-label="복원 버전"
          onChange={(e) => restore(+e.target.value)}
        >
          <option value="0">이전 설정 선택</option>
          {admin.history.map((v) => (
            <option
              disabled={v.version === s.version}
              key={v.version}
              value={v.version}
            >
              v{v.version} · {v.at.slice(0, 16)} · {v.by}
              {v.restoredFrom ? " (v" + v.restoredFrom + " 복원)" : ""}
            </option>
          ))}
        </select>
        <button disabled={!version || changed} onClick={() => run("restore")}>
          설정 복원
        </button>
      </div>
      {changed && (
        <p role="alert">
          설정이 변경되었습니다. 현재 초안을 확인하세요.{" "}
          <button onClick={done}>초안 닫고 다시 조회</button>
        </p>
      )}
      {message && <p role="alert">{message}</p>}
    </fieldset>
  );
}
function Records({
  port,
  access: a,
  feature,
  archive,
  person,
  select,
}: {
  port: ChurchPort;
  access: Access;
  feature: Feature;
  archive: boolean;
  person?: number;
  select: (k: string, id?: number) => void;
}) {
  const [text, search] = useState(""),
    [rows, list] = useState<Row[]>([]),
    [counter, refresh] = useState(0);
  const [draft, edit] = useState<Data>(),
    [selected, open] = useState<Row>(),
    [batch, review] = useState<ImportBatch>();
  const [message, report] = useState(""),
    [busy, lock] = useState(false);
  const [limit, more] = useState(50);
  const live = useRef(false);
  const directory = feature === "directory",
    g = a.grant;
  const q: Query = {
    churchId: a.churchId,
    version: a.version,
    feature,
    archive,
  };
  useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
    };
  }, []);
  useEffect(() => {
    let valid = true;
    list([]);
    more(50);
    port
      .list({
        churchId: a.churchId,
        version: a.version,
        feature,
        archive,
        person,
        search: text,
      })
      .then((r) => {
        if (valid) list(r);
      })
      .catch((e) => {
        if (valid) report(fail(e));
      });
    return () => {
      valid = false;
    };
  }, [port, a, feature, archive, person, text, counter]);
  async function act(fn: () => Promise<void>) {
    lock(true);
    report("");
    try {
      await fn();
    } catch (e) {
      report(fail(e));
    } finally {
      lock(false);
    }
  }
  function reset() {
    open(undefined);
    edit(undefined);
    search("");
    refresh((v) => v + 1);
  }
  async function download() {
    const data = await port.exportRows({ ...q, search: text });
    if (!live.current) return;
    const blob = new Blob([JSON.stringify(data)], { type: "application/json" });
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = "directory.json";
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  }
  return (
    <fieldset disabled={busy} className="hm-card">
      <div className="hm-line">
        <input
          aria-label="명부 검색"
          placeholder={
            (directory
              ? ["이름", ...(a.fields.group !== "hidden" ? [a.term] : [])].join(
                  " · ",
                )
              : label(feature, a)) + " 검색"
          }
          value={text}
          onChange={(e) => {
            search(e.target.value);
            open(undefined);
            edit(undefined);
          }}
        />
        <span>{rows.length}건</span>
        {directory && g.create && (
          <button
            className="hm-btn-primary"
            onClick={() => {
              open(undefined);
              edit({});
            }}
          >
            교인 등록
          </button>
        )}
        {directory && g.export && (
          <button onClick={() => act(download)}>내보내기</button>
        )}
      </div>
      {feature === "group" && (
        <p>
          {a.term} · {a.leader} · {a.categories.join(" / ")}
        </p>
      )}
      <div className="hm-grid">
        <div>
          {rows.slice(0, limit).map((r) => (
            <button
              className="hm-person"
              key={r.id}
              aria-pressed={selected?.id === r.id}
              onClick={() => {
                open(r);
                edit(undefined);
              }}
            >
              {r.values.name}{" "}
              {r.summary ??
                (r.values.group ? a.term + " " + r.values.group : "")}
            </button>
          ))}
          {rows.length > limit && (
            <button onClick={() => more(limit + 50)}>50명 더 보기</button>
          )}
        </div>
        <div>
          {draft ? (
            <form
              onSubmit={(e) => {
                e.preventDefault();
                act(async () => {
                  const id = await port.write(
                    { ...q, id: selected?.id },
                    draft,
                    selected?.revision,
                  );
                  if (!id) throw Error();
                  reset();
                  report("저장했습니다.");
                });
              }}
            >
              {keys
                .filter(
                  (k) =>
                    !["hidden", "readonly"].includes(a.fields[k]) &&
                    (selected || a.fields[k] !== "detail") &&
                    (!selected ||
                      !["email", "phone"].includes(k) ||
                      k in selected.values),
                )
                .map((k) => (
                  <label key={k}>
                    {label(k, a)}
                    {a.fields[k] === "required" ? " *" : ""}
                    <input
                      aria-label={label(k, a)}
                      required={a.fields[k] === "required"}
                      placeholder={
                        k === "group"
                          ? "G1 / G2"
                          : k === "department"
                            ? "D1 / D2"
                            : ""
                      }
                      value={draft[k] ?? selected?.values[k] ?? ""}
                      onChange={(e) => edit({ ...draft, [k]: e.target.value })}
                    />
                  </label>
                ))}
              <div className="hm-line">
                <button className="hm-btn-primary" type="submit">
                  명부 저장
                </button>
                <button type="button" onClick={() => edit(undefined)}>
                  취소
                </button>
              </div>
            </form>
          ) : (
            selected && (
              <>
                <h3>상세</h3>
                {keys
                  .filter((k) => selected.values[k])
                  .map((k) => (
                    <p key={k}>
                      {label(k, a)} · {selected.values[k]}
                    </p>
                  ))}
                {selected.summary}
                {directory && (
                  <div className="hm-line">
                    {g.edit && <button onClick={() => edit({})}>수정</button>}
                    {a.cards.map((k) => (
                      <button key={k} onClick={() => select(k, selected.id)}>
                        {label(k, a)} 보기
                      </button>
                    ))}
                  </div>
                )}
              </>
            )
          )}
        </div>
      </div>
      {port.history && (!directory || selected) && (
        <HistoryPanel
          api={port.history}
          access={a}
          query={{ ...q, person: directory ? selected?.id : person }}
        />
      )}
      {directory &&
        port.relations &&
        a.grant.allowed.some((k) =>
          ["family", "group", "department"].includes(k),
        ) && (
          <RelationsPanel
            api={port.relations}
            revision={counter}
            a={a}
            q={q}
            person={selected?.id}
            refresh={reset}
          />
        )}
      {directory && g.create && a.management && port.migration && (
        <MigrationPanel api={port.migration} q={q} refresh={reset} />
      )}
      {directory && g.create && a.management && !port.migration && (
        <details>
          <summary>CSV 일괄 등록</summary>
          <input
            type="file"
            accept=".csv"
            aria-label="합성 CSV"
            onChange={(e) => {
              const file = e.target.files?.[0];
              review(undefined);
              e.target.value = "";
              if (file)
                act(async () =>
                  review(checkedBatch(await port.review(q, file))),
                );
            }}
          />
          {batch && (
            <p>
              검사 {batch.summary.total_rows}행 · 중복{" "}
              {batch.summary.duplicate_rows} · 오류 {batch.summary.error_rows}
              <button
                disabled={
                  !!batch.summary.error_rows || !batch.summary.valid_rows
                }
                onClick={() =>
                  act(async () => {
                    const result = checkedApply(
                      await port.apply(q, batch.id),
                      batch,
                    );
                    report(result.created + "명 등록");
                    review(undefined);
                    reset();
                  })
                }
              >
                검사 자료 등록
              </button>
            </p>
          )}
        </details>
      )}
      {message && <p role="status">{message}</p>}
    </fieldset>
  );
}
