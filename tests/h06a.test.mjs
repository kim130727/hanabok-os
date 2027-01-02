import { createTenantPaymentsPort } from "../src/adapters/erpAdapter.ts";
import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { createTenantMembersPort } from "../src/adapters/membersAdapter.ts";
import { resetLocalWorkspace } from "../src/local/localWorkspaceStore.ts";
const local = (id = "A") => createTenantMembersPort({ id, isDemo: true }, null);
async function synthetic(value = "가상,둘") {
  const book = new ExcelJS.Workbook();
  const s = book.addWorksheet("명부");
  s.addRows([["교적번호", "성명"], ["001", "가상하나"], [], ["002", value]]);
  return new File([await book.xlsx.writeBuffer()], "test.xlsx");
}
test("H06A XLSX original 2, staged 2, applied 2, replay 0", async () => {
  const ws = resetLocalWorkspace(),
    n = ws.members.items.length,
    port = local();
  const file = await synthetic(),
    batch = await port.stageImport(file);
  assert.equal(batch.filename, file.name);
  assert.deepEqual(
    batch.rows.map((r) => r.row_number),
    [2, 4],
  );
  assert.equal(batch.summary.valid_rows, 2);
  assert.equal(ws.members.items.length, n);
  assert.equal((await port.applyImport(batch.id)).created, 2);
  assert.ok(ws.members.items.some((m) => m.member_no === "001"));
  assert.equal(
    (await port.applyImport((await port.stageImport(file)).id)).created,
    0,
  );
  assert.equal(ws.members.items.length, n + 2);
});
test("H06A rejects invalid workbook, formulas and cross-tenant handles", async () => {
  const ws = resetLocalWorkspace(),
    n = ws.members.items.length,
    port = local();
  await assert.rejects(port.stageImport(new File(["broken"], "a.xlsx")));
  await assert.rejects(
    port.stageImport(await synthetic({ formula: "1+1", result: 2 })),
  );
  assert.throws(() => local("B"));
  assert.throws(() => createTenantMembersPort({ id: "A" }, { tenantId: "B" }));
  assert.equal(ws.members.items.length, n);
});

test("H06A manual stale workspace reads and direct cross-church confirmation blocked", async () => {
  resetLocalWorkspace();
  const old = local();
  const ws = resetLocalWorkspace();
  local("B");
  await assert.rejects(old.listMembers({}), /작업 공간/);
  await assert.rejects(old.listGroups(), /작업 공간/);
  const pay = createTenantPaymentsPort(
    { id: "A", isDemo: true },
    null,
    async () => assert.fail(),
  );
  const item = ws.erp.payables[0],
    before = item.remaining_amount;
  await assert.rejects(pay.confirm(item.id, 100, "ref"), /다른 교회/);
  assert.equal(item.remaining_amount, before);
});
