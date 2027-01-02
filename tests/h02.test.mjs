import { checkDraft, checkExpenseAction, approvalId } from "../src/modules/erp/erpReceipt.ts";
import { checkedBatch, checkedApply } from "../src/modules/members/importBatch.ts";
import test from "node:test";
import assert from "node:assert/strict";
import { createTenantErpApiRequest, createTenantPaymentsPort } from "../src/adapters/erpAdapter.ts";
import { createTenantMembersPort } from "../src/adapters/membersAdapter.ts";
import { loadLocalWorkspace, resetLocalWorkspace, parseLocalWorkspaceJson, serializeLocalWorkspace } from "../src/local/localWorkspaceStore.ts";

const tenant = { id: "h02", isDemo: true };
const api = () => createTenantErpApiRequest(tenant, null, null);
const members = () => createTenantMembersPort(tenant, null);
const expenses = "/api/v1/erp/expenses/";
const post = (body) => ({ method: "POST", body: JSON.stringify(body) });
const csv = (text) => new File([text], "h02.csv");

test("H02: line totals survive save, reload and a new adapter", async () => {
  resetLocalWorkspace();
  const request = api();
  const lines = [{ amount: 200000 }, { amount: 150000 }];
  const { expense } = await request(expenses, post({ lines }));
  assert.equal(expense.total_amount, 350000);
  const saved = parseLocalWorkspaceJson(serializeLocalWorkspace()).erp.expenses[0];
  assert.equal(saved.remaining_amount, 350000);
  assert.deepEqual(saved.lines, lines);
  for (const amount of ["350000", "350,000원", "₩350,000", "35만 원"]) {
    const r = await api()(expenses, post({ amount }));
    assert.equal(r.expense.total_amount, 350000);
    assert.notEqual(r.expense.id, expense.id);
  }
  const multi = await request(expenses, post({lines:[{amount:"20만원"},{amount:"150,000 원"},{amount:1}]}));
  assert.equal(multi.expense.total_amount, 350001);
  assert.equal((await request(expenses + "?page=1")).expenses[0].id, multi.expense.id);
});

test("H02: no empty, malformed, inconsistent or overflowing drafts", async () => {
  const ws = resetLocalWorkspace();
  const before = structuredClone(ws.erp);
  const request = api();
  for (const body of [{}, {lines:[]}, {lines:[{}]}, {lines:[null]}, {lines:[{amount:1}],total_amount:2},
    {lines:[{amount:Number.MAX_SAFE_INTEGER},{amount:1}]},
    ...[true,null,0,-1,"",1.5,"1,00","oops","1e3"].map(amount => ({lines:[{amount}]}))]) {
    await assert.rejects(request(expenses, post(body)), /금액|항목/);
  }
  await assert.rejects(createTenantErpApiRequest({id:"other"},null,null)(expenses,post({amount:1})),/권한|로그인/);
  assert.deepEqual(ws.erp,before);
});

test("H02: payment and unsupported approval never create drafts or claim success", async () => {
  const ws = resetLocalWorkspace();
  const before = structuredClone(ws);
  const request = api();
  for (let i=0;i<2;i++) {
    for (const route of [expenses+"501/payments/",expenses+"501/submit/","/api/eapproval/draft","/api/eapproval/submit"]) {
      await assert.rejects(request(route,post({amount:1000})),{code:"UNSUPPORTED"});
    }
  }
  await assert.rejects(request(expenses+"1/payments/",post({amount:1})),/찾을/);
  await assert.rejects(request(expenses+"0/payments/",post({amount:1})),/ID/);
  await assert.rejects(createTenantErpApiRequest({id:"other"},null,null)(expenses+"501/payments/",post({amount:1})),/권한|로그인/);
  assert.deepEqual(ws,before);
});

test("H02: supported local queue preserves approval and rejects duplicate references", async () => {
  const ws = resetLocalWorkspace();
  const port = () => createTenantPaymentsPort(tenant,null,async()=>null);
  const target = ws.erp.payables[0];
  const before = target.remaining_amount;
  await assert.rejects(port().confirm(target.id,-1,"bad"));
  await assert.rejects(port().confirm(target.id,before+1,"large"));
  await port().confirm(target.id,1000,"ref");
  await assert.rejects(port().confirm(target.id,1000,"ref"),/중복/);
  assert.equal(target.remaining_amount,before-1000);
  assert.equal(ws.erp.expenses[0].approval_document_id,9001);
  assert.equal(ws.erp.expenses[0].remaining_amount,before-1000);
});

test("H02: two CSV rows are staged only, then applied once in the same workspace", async () => {
  const ws = resetLocalWorkspace();
  const initial = ws.members.items.length;
  const port = members();
  const file = csv("name\na\nb\n");
  const batch = await port.stageImport(file);
  assert.deepEqual(batch.summary,{total_rows:2,valid_rows:2,duplicate_rows:0,error_rows:0});
  assert.equal(ws.members.items.length,initial);
  await assert.rejects(members().applyImport(batch.id));
  await assert.rejects(createTenantMembersPort({id:"other"},null).stageImport(file));
  assert.deepEqual(await port.applyImport(batch.id),{created:2,skipped:0});
  await assert.rejects(port.applyImport(batch.id));
  const again = await port.stageImport(file);
  assert.equal(again.summary.duplicate_rows,2);
  assert.deepEqual(await port.applyImport(again.id),{created:0,skipped:2});
  assert.equal(ws.members.items.length,initial+2);
  assert.equal(new Set(ws.members.items.map(m=>m.id)).size,initial+2);
});

test("H02: physical row numbers, quoting, invalid data, stale batches and duplicate recheck", async () => {
  resetLocalWorkspace();
  const first = members(), second = members();
  for (const bad of ["", "x\na", "name\n\n", "성명,이름\na,b"]) await assert.rejects(first.stageImport(csv(bad)));
  const file = csv('\uFEFF교적번호,성명,연락처\r\nA,"합성,가",010-0000-1001\r\n\r\nB,,\nA,중복,\nC,열누락\n');
  const batch = await first.stageImport(file);
  assert.deepEqual(batch.summary,{total_rows:4,valid_rows:1,duplicate_rows:1,error_rows:2});
  assert.equal(batch.rows[1].row_number,4);
  assert.ok(batch.rows[1].errors.length);
  const other = await second.stageImport(file);
  assert.deepEqual(await first.applyImport(batch.id),{created:1,skipped:3});
  assert.deepEqual(await second.applyImport(other.id),{created:0,skipped:4});
  assert.equal(loadLocalWorkspace().members.items.find(m=>m.member_no==="A").name,"합성,가");
  const stale = await first.stageImport(csv("name\nc"));
  resetLocalWorkspace();
  await assert.rejects(first.applyImport(stale.id));
});

test("H02: cross-church handles fail before a read, token or write", async () => {
  const church = {id:"other",mode:"unified"};
  const wrong = {tenantId:"unrelated"};
  const request = createTenantErpApiRequest(church,wrong,{uid:"synthetic"});
  await assert.rejects(request(expenses,post({amount:1})),/다른 교회/);
  const port = createTenantPaymentsPort(church,wrong,async()=>assert.fail("token requested"));
  await assert.rejects(port.queue(),/다른 교회/);
  await assert.rejects(port.confirm(501,1,"x"),/다른 교회/);
});

test("H02: OS ports meet the ERP and Members receipt checks", async () => {
  const ws = resetLocalWorkspace();
  const prior = ws.erp.expenses.map(e => e.id);
  const request = api();
  const result = await request(expenses,post({lines:[{amount:"20만원"},{amount:"150,000원"}]}));
  checkDraft(result,350000,prior);
  assert.throws(() => checkDraft(result,0,prior));
  assert.throws(() => approvalId({ok:true},true));
  await assert.rejects(checkExpenseAction(request,{},result.expense.id));
  const port = members();
  const batch = checkedBatch(await port.stageImport(csv("name\na\nb")));
  const applied = checkedApply(await port.applyImport(batch.id),batch);
  assert.equal(applied.created,2);
  assert.throws(() => checkedApply({created:0,skipped:0},batch));
});
