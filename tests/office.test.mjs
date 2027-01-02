import test from "node:test";
import assert from "node:assert/strict";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import {
  fixture,
  input,
  forms,
  note,
  title,
  copy,
  preview,
} from "./office-fixture.mjs";
import { createTenantOfficePort } from "../src/adapters/officeAdapter.ts";
import {
  subscribeLocalWorkspace,
  resetLocalWorkspace,
} from "../src/local/localWorkspaceStore.ts";
import { buildBoundOfficeBinary } from "../src/modules/office/adapters/office/templateBinder.ts";
import { verifyCopy } from "../src/agent/verifyCopy.ts";
import { fixture as previous, expense, inspect } from "./agent-fixture.mjs";

function result(r) {
  assert.equal(r.status, "succeeded", JSON.stringify(r));
  return r.output;
}
function denied(r, code = "INVALID_INPUT") {
  assert.equal(r.status, "failed");
  assert.equal(r.error, code);
  assert.ok(!r.output);
}
async function reviewed(f) {
  return result(await f.review()).previewId;
}
async function generated(f) {
  const id = await reviewed(f),
    report = f.session.report(id);
  const r = result(await f.build(id));
  const artifact = f.session.artifact(r.artifactId);
  assert.equal(artifact.bytes.length, r.byteLength);
  return { previewId: id, report, ...r, ...artifact };
}
const original = async () =>
  (
    await buildBoundOfficeBinary({
      ...forms[0],
      documentTitle: "원본",
      dataJson: { subject: "합성 원본", date: "2027-01-02" },
    })
  ).bytes;
function port() {
  resetLocalWorkspace();
  return createTenantOfficePort(
    { id: "local", isDemo: true },
    null,
    null,
    null,
  );
}
test("01 approved template and preview only", async () => {
  const f = fixture();
  assert.deepEqual(f.session.templates(), forms);
  assert.equal(result(await f.review()).fieldCount, 4);
  assert.deepEqual(
    f.metrics.map((m) => m[0]),
    ["preview"],
  );
  assert.equal(f.session.artifact("bad"), undefined);
  denied(await f.review({ ...input(), templateId: "other" }), "FORBIDDEN");
  denied(await f.review({ ...input(), templateVersion: "old" }), "STALE");
});
test("02 O1 missing required field", async () => {
  const f = fixture(),
    i = input();
  i.fields.shift();
  denied(await f.review(i));
  assert.equal(f.session.problem().key, "subject");
  assert.equal(f.metrics.length, 0);
});
test("03 duplicate field", async () => {
  const f = fixture(),
    i = input();
  i.fields.push(i.fields[0]);
  denied(await f.review(i));
});
test("04 O1 duplicate binding target", async () => {
  const f = fixture();
  f.options[0].bindingsJson.note.target = "hb_subject";
  denied(await f.review());
  assert.equal(f.metrics.length, 0);
});
test("05 malformed date, integer, unsupported format", async () => {
  const f = fixture();
  for (const [at, value] of [
    [1, "2027-02-29"],
    [2, "-1"],
    [2, "1.2"],
    [2, "10000"],
    [0, "  "],
  ]) {
    const i = input();
    i.fields[at].value = value;
    denied(await f.review(i));
    if (at === 1) assert.equal(f.session.problem().key, "date");
  }
  f.options[0].bindingsJson.note.kind = "xlsx_cell";
  denied(await f.review());
});
test("06 system, inherited and unknown keys", async () => {
  const f = fixture();
  for (const key of [
    "churchName",
    "templateName",
    "schemaJson",
    "bindingsJson",
    "docType",
    "__proto__",
    "arbitrary",
  ]) {
    const i = input();
    i.fields.push({ key, value: "override" });
    denied(await f.review(i));
  }
  assert.deepEqual(f.options, forms);
});
test("07 explicit vs defaults, immutable report", async () => {
  const f = fixture(),
    id = await reviewed(f);
  const report = f.session.report(id);
  assert.deepEqual(
    report.map((v) => v.source),
    ["input", "input", "input", "input", "default"],
  );
  report[4].formattedValue = "other";
  assert.equal(f.session.report(id)[4].formattedValue, "교육부");
  const i = input();
  i.fields.push({ key: "department", value: "교육부" });
  assert.equal(result(await f.review(i)).fieldCount, 5);
  assert.equal(f.session.report(id), undefined);
});
for (const [i, form] of forms.entries())
  test("08–10 O2 real DOCX " + form.id, async () => {
    const f = fixture(i);
    const a = await generated(f);
    assert.equal(strFromU8(a.bytes.slice(0, 2)), "PK");
    const values = verifyCopy(a.bytes, title, a.report);
    assert.deepEqual(
      [...values.values()],
      [
        "교육 Office " + (i + 1),
        "2028년 02월 29일",
        "1,234",
        note,
        form.schemaJson.properties.department.default,
      ],
    );
    a.bytes.fill(0);
    assert.notEqual(f.session.artifact(a.artifactId).bytes[0], 0);
    assert.ok(!JSON.stringify(f.events).includes("Office " + (i + 1)));
  });
test("11–12 real OS port original, live edit, list and write counters", async (t) => {
  const api = port(),
    bytes = await original();
  const { document: doc } = await api.uploadDocument({
    file: new File([bytes], "original.docx"),
  });
  const { document: editing } = await api.createDocument({
    title: "편집 중",
    doc_type: "HTML",
    content: "합성 편집 내용",
  });
  const snapshot = async () =>
    structuredClone([
      await api.getDocument(doc.id),
      await api.getDocumentBytes(doc.id),
      await api.getDocument(editing.id),
      await api.listDocuments(),
    ]);
  const before = await snapshot();
  const watch = [
    "createDocument",
    "updateDocument",
    "deleteDocument",
    "uploadDocument",
    "saveDocumentBytes",
  ].map((k) => t.mock.method(api, k));
  const network = t.mock.method(globalThis, "fetch", () =>
    assert.fail("network"),
  );
  let writes = 0;
  const off = subscribeLocalWorkspace(() => writes++);
  try {
    const f = fixture();
    denied(await f.review({ ...input(), fields: input().fields.slice(1) }));
    f.options[0].bindingsJson.date.target = "hb_subject";
    denied(await f.review());
    assert.equal(f.metrics.length, 0);
    await generated(fixture());
    assert.deepEqual(await snapshot(), before);
    assert.deepEqual(new Uint8Array(before[1].buffer), bytes);
    assert.equal(writes, 0);
    for (const w of [...watch, network]) assert.equal(w.mock.callCount(), 0);
  } finally {
    off();
  }
});
for (const [name, change] of [
  ["13 O3 tab", (f) => (f.p.document.tab = "another")],
  ["13 O3 active document", (f) => (f.p.document.id = "meeting")],
  ["14 O3 version", (f) => (f.p.document.version = "v2")],
  ["14 O3 template contents", (f) => (f.options[0].templateName = "revised")],
  ["15 field edited", (f) => f.session.clear()],
  ["21 expiry", (f) => (f.state.now += 60000)],
])
  test(name + " STALE", async () => {
    const f = fixture(),
      id = await reviewed(f);
    change(f);
    denied(await f.build(id), "STALE");
    assert.equal(f.metrics.length, 1);
    assert.equal(f.session.report(id), undefined);
  });
test("16 foreign tenant, user and session cannot read or build", async () => {
  for (const k of ["church", "user", "session"]) {
    const f = fixture(),
      a = await generated(f);
    f.p[k] = "foreign";
    denied(await f.build(a.previewId), "FORBIDDEN");
    assert.equal(f.session.report(a.previewId), undefined);
    assert.equal(f.session.artifact(a.artifactId), undefined);
  }
});
test("17 read only and document-level ACL", async () => {
  const f = fixture();
  f.p.permissions = ["office.read"];
  const id = await reviewed(f);
  denied(await f.build(id), "FORBIDDEN");
  f.p.permissions.push("office.edit");
  f.state.read = false;
  denied(await f.build(id), "FORBIDDEN");
  assert.equal(f.metrics.length, 1);
});
test("18 revoked before dispatch or during generation", async () => {
  const f = fixture(),
    id = await reviewed(f);
  f.p.permissions = [];
  denied(await f.build(id), "FORBIDDEN");
  assert.equal(f.metrics.length, 1);
  const g = fixture(),
    other = await reviewed(g);
  g.state.hook = (stage) => {
    if (stage === "build") g.p.permissions = [];
  };
  denied(await g.build(other), "FORBIDDEN");
});
test("19 catalog disabled and church switch disabled", async () => {
  const f = fixture(0, true);
  denied(await f.review(), "UNSUPPORTED");
  denied(await f.build("preview"), "UNSUPPORTED");
  assert.deepEqual(f.metrics, []);
  const g = fixture(),
    id = await reviewed(g);
  g.enabled.clear();
  denied(await g.build(id), "UNSUPPORTED");
  denied(await g.review(), "UNSUPPORTED");
  assert.equal(g.metrics.length, 1);
});
test("20 invalid IDs, broken package, missing values and dangling relationships", async () => {
  const f = fixture(),
    a = await generated(f);
  assert.equal(f.session.artifact("missing"), undefined);
  f.p.document.tab = "other";
  assert.equal(f.session.artifact(a.artifactId), undefined);
  assert.throws(() => verifyCopy(a.bytes.slice(0, 100), title, a.report));
  for (const [part, from, to] of [
    ["word/document.xml", "hb_note", "hb_unknown"],
    ["word/document.xml", "교육부</w:t>", "{{missing}}</w:t>"],
    ["word/document.xml", "</w:body>", ""],
    ["_rels/.rels", "word/document.xml", "word/absent.xml"],
  ]) {
    const zip = unzipSync(a.bytes),
      xml = strFromU8(zip[part]);
    assert.ok(xml.includes(from));
    zip[part] = strToU8(xml.replace(from, to));
    assert.throws(() => verifyCopy(zipSync(zip), title, a.report));
  }
});
test("22 concurrent and sequential duplicate generation", async () => {
  const f = fixture(),
    id = await reviewed(f);
  const [first, second] = await Promise.all([f.build(id), f.build(id)]);
  result(first);
  denied(second, "CONFLICT");
  denied(await f.build(id), "CONFLICT");
  assert.equal(f.metrics.filter((a) => a[0] === "build").length, 1);
});
test("23 manual Office open, edit, save and reload with catalog off", async () => {
  const f = fixture(0, true),
    api = port();
  assert.equal(f.session.templates().length, 0);
  const { document: d } = await api.uploadDocument({
    file: new File([await original()], "source.docx"),
  });
  const { bytes: updated, report } = await buildBoundOfficeBinary({
    ...forms[1],
    documentTitle: "수동 저장",
    dataJson: { subject: "수동 편집", date: "2027-01-03" },
  });
  const saved = await api.saveDocumentBytes(d.id, updated, {
    expectedTitle: "수동 저장",
  });
  assert.equal(saved.document.version, 2);
  const read = await api.getDocumentBytes(d.id);
  assert.equal(read.title, "수동 저장");
  assert.deepEqual(new Uint8Array(read.buffer), updated);
  assert.equal(
    verifyCopy(updated, "수동 저장", report).get("hb_subject"),
    "수동 편집",
  );
});
test("24 H06B ERP and Members regression", async () => {
  assert.equal(result(await previous("web").run(expense)).totalKrw, 350000);
  assert.equal(result(await previous().run(inspect)).valid, 2);
});
