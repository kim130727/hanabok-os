import { OfficeSession, preview, copy } from "../src/agent/officeSession.ts";
import catalog from "../docs/agent/examples/catalog.json" with { type: "json" };
export { preview, copy };
/** @type {import("../src/agent/officeSession.ts").Template[]} */
export const forms = [
  "교육부 행사 안내문",
  "회의 일정 및 회의록",
  "부서별 업무 요청서",
].map((templateName, i) => ({
  id: ["event", "meeting", "request"][i],
  version: "v1",
  templateName,
  churchName: "합성교회",
  docType: "DOCX",
  schemaJson: {
    type: "object",
    required: ["subject", "date"],
    properties: {
      subject: { type: "string", title: ["행사명", "회의명", "요청명"][i] },
      date: { type: "string", title: "일자", format: "date" },
      people: { type: "integer", minimum: 1, maximum: 9999, title: "인원" },
      note: {
        type: "string",
        title: ["안내", "회의록", "요청 내용"][i],
        "x-widget": "textarea",
      },
      department: {
        type: "string",
        title: "부서",
        default: ["교육부", "위원회", "관리부"][i],
      },
    },
  },
  bindingsJson: Object.fromEntries(
    ["subject", "date", "people", "note", "department"].map((k) => [
      k,
      { kind: "docx_content_control", target: "hb_" + k },
    ]),
  ),
}));
export const note = "  앞 한글 & <교실> \"English\" '반복'\n\n반복 반복  ";
export const input = (i = 0) => ({
  templateId: forms[i].id,
  templateVersion: "v1",
  fields: [
    { key: "subject", value: "교육 Office " + (i + 1) },
    { key: "date", value: "2028-02-29" },
    { key: "people", value: "1234" },
    { key: "note", value: note },
  ],
});
export const title = '합성 & <검토> "사본"';
export function fixture(index = 0, off = false) {
  const options = structuredClone(forms);
  const p = {
    church: "a",
    user: "user",
    session: "test",
    epoch: "1",
    permissions: ["office.read", "office.edit"],
    runtime: "web",
    canQuery: false,
    expires: 1e12,
    document: { tab: "tab1", id: options[index].id, version: "v1" },
  };
  const enabled = new Set([preview, copy]),
    events = [],
    metrics = [];
  const state = { now: 5, read: true };
  const host = {
    resolve: () => p,
    now: () => state.now,
    templates: (principal) =>
      state.read && principal.church === "a" ? options : [],
    previewMs: 60000,
    audit: (event) => {
      events.push(event);
      return true;
    },
    enabled: (church, t) => enabled.has(t.name),
    measure: (...args) => {
      metrics.push(args);
      state.hook?.(...args);
    },
  };
  const session = new OfficeSession(
    host,
    off
      ? undefined
      : catalog.map((t) => ({ ...t, enabled: enabled.has(t.name) })),
  );
  const review = (data = input(index)) => session.submit(preview, data);
  const build = (id, name = title) =>
    session.submit(copy, { previewId: id, title: name });
  return {
    session,
    review,
    build,
    p,
    state,
    host,
    enabled,
    options,
    events,
    metrics,
  };
}
