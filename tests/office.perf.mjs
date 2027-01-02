// node --expose-gc --import tsx tests/office.perf.mjs
// Optional independent reader requires python-docx. No files are written.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fixture, note, forms, title } from "./office-fixture.mjs";
const independent = `
from docx import Document
from io import BytesIO
import sys,json
from docx.oxml.ns import qn
doc=Document(BytesIO(sys.stdin.buffer.read()))
values={}
for sdt in doc.element.iter(qn('w:sdt')):
 tag=sdt.find(qn('w:sdtPr')).find(qn('w:tag')).get(qn('w:val'))
 assert tag not in values
 values[tag]=''.join(('\\n' if x.tag==qn('w:br') else (x.text or '')) for x in sdt.iter() if x.tag in [qn('w:br'),qn('w:t')])
print(json.dumps([doc.core_properties.title,values]))
`;
async function cycle(f, index, check) {
  const start = performance.now();
  const review = await f.review();
  const reviewed = performance.now();
  assert.equal(review.status, "succeeded");
  const id = review.output.previewId;
  const built = await f.build(id);
  const elapsed = performance.now() - reviewed;
  assert.equal(built.status, "succeeded");
  const { artifactId, byteLength } = built.output;
  const { bytes } = f.session.artifact(artifactId);
  assert.equal(byteLength, bytes.length);
  const stages = Object.fromEntries(
    f.metrics.splice(0).map(([key, ms]) => [key, Number(ms.toFixed(2))]),
  );
  if (check) {
    const proc = spawnSync("python", ["-B", "-c", independent], {
      input: bytes,
    });
    assert.equal(proc.status, 0, proc.stderr.toString().slice(0, 180));
    assert.deepEqual(JSON.parse(proc.stdout.toString()), [
      title,
      {
        hb_subject: "교육 Office " + (index + 1),
        hb_date: "2028년 02월 29일",
        hb_people: "1,234",
        hb_note: note,
        hb_department: forms[index].schemaJson.properties.department.default,
      },
    ]);
    console.log(
      forms[index].id,
      byteLength,
      "bytes, python-docx 5/5",
      stages,
      "end-to-end preview/copy ms",
      (reviewed - start).toFixed(2),
      elapsed.toFixed(2),
    );
  }
  f.session.clear();
  assert.equal(f.session.report(id), undefined);
  assert.equal(f.session.artifact(artifactId), undefined);
  f.events.length = 0;
  return { ...stages, preview: reviewed - start };
}
for (let i = 0; i < 3; i++) await cycle(fixture(i), i, true);
const f = fixture();
const heap = () => {
  global.gc();
  return process.memoryUsage().heapUsed;
};
for (let i = 0; i < 3; i++) await cycle(f, 0, false);
const initial = heap(),
  results = [];
for (let i = 0; i < 20; i++) results.push(await cycle(f, 0, false));
const final = heap();
console.log(
  "20 cleared, heap before/after/delta",
  initial,
  final,
  final - initial,
);
for (const key of ["preview", "build", "reopen"])
  console.log(
    key,
    "median ms",
    results
      .map((r) => r[key])
      .sort((a, b) => a - b)[10]
      .toFixed(2),
  );
