// node --expose-gc --import tsx tests/expense.perf.mjs
import assert from "node:assert/strict";
import { fixture } from "./expense-fixture.mjs";
function heap() {
  global.gc();
  return process.memoryUsage().heapUsed;
}
for (const n of [2, 10, 100]) {
  const f = fixture(n),
    times = [];
  const round = async () => {
    const start = performance.now(),
      r = await f.run();
    assert.equal(r.status, "succeeded");
    assert.equal(r.output.lineCount, n);
    assert.equal(r.output.totalKrw, 200000 + 150000 * (n - 1));
    const elapsed = performance.now() - start;
    f.session.clear();
    assert.equal(f.session.reviewed(), undefined);
    f.events.length = 0;
    return elapsed;
  };
  for (let i = 0; i < 5; i++) await round();
  const initial = heap();
  for (let i = 0; i < 50; i++) times.push(await round());
  const final = heap();
  times.sort((a, b) => a - b);
  console.log(
    n,
    "rows x50, median ms",
    ((times[24] + times[25]) / 2).toFixed(3),
    "heap",
    initial,
    final,
    final - initial,
  );
}
