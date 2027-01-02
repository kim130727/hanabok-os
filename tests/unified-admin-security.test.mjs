import test from "node:test";
import assert from "node:assert/strict";
import { MemoryFirestoreStore } from "../functions/_lib/firestoreRest.ts";
import {
  DEFAULT_ROLES_TEMPLATE,
  getChurchAccess,
  hasChurchPermission,
} from "../functions/_lib/authorization.ts";
import {
  handleBootstrapAdmin,
  handleCreateChurch,
  handleListChurches,
} from "../functions/api/admin/platform.ts";
import {
  handleAcceptInvitation,
  handleChurchAdminOverview,
  handleUpdateChurchAccess,
  handleUpsertApprovalPolicy,
  handleUpsertChurchRole,
} from "../functions/api/admin/church.ts";
import { canAccessModule } from "../src/tenant/permissions.ts";
import {
  __resetLocalWorkspaceForTests,
  loadLocalWorkspace,
  parseLocalWorkspaceJson,
  serializeLocalWorkspace,
  updateLocalWorkspace,
} from "../src/local/localWorkspaceStore.ts";
import {
  decryptLocalWorkspace,
  encryptLocalWorkspace,
  isEncryptedHanabokFile,
} from "../src/local/localCrypto.ts";
import {
  handleConfirmPayment,
  handleDecideApproval,
  handleReassignApproval,
  handleSubmitApproval,
} from "../functions/api/approvals.ts";
import {
  MAX_PRESIGN_EXPIRY_SECONDS,
  onRequestPost as onPresignPost,
  sanitizeAndScopeObjectKey,
} from "../functions/api/storage/presign.ts";
import { resolveTenantFromLocation } from "../src/tenant/registry.ts";
import { tenantCollectionPath } from "../src/tenant/firebasePool.ts";

const TEST_ENV = {
  UNIFIED_FIREBASE_PUBLIC_JSON: JSON.stringify({
    apiKey: "test-key",
    authDomain: "hanabok.firebaseapp.com",
    projectId: "hanabok-unified",
    appId: "1:123:web:abc",
  }),
  BOOTSTRAP_ADMIN_SECRET: "super-secret-once",
  SHARED_STORAGE_JSON: JSON.stringify({
    provider: "r2",
    endpoint: "https://example.r2.cloudflarestorage.com",
    region: "auto",
    bucket: "hanabok-private",
    accessKeyId: "AKIA_TEST",
    secretAccessKey: "SECRET_TEST",
  }),
};

function makeFakeVerifier(usersByToken) {
  return async (token, projectId) => {
    const u = usersByToken[token];
    if (!u) throw new Error("유효하지 않은 토큰입니다.");
    return {
      uid: u.uid,
      email: u.email,
      projectId,
      exp: Math.floor(Date.now() / 1000) + 3600,
      iat: Math.floor(Date.now() / 1000) - 10,
    };
  };
}

function jsonReq(url, method, token, body) {
  return new Request(url, {
    method,
    headers: {
      "Content-Type": "application/json",
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
    },
    ...(body !== undefined ? { body: JSON.stringify(body) } : {}),
  });
}

test("통합형 경로 해석 및 tenantCollectionPath는 교회 하위 경로를 강제한다", () => {
  assert.equal(
    resolveTenantFromLocation({ hostname: "os.hanabok.org", pathname: "/admin", search: "" }).routeKind,
    "platform-admin",
  );
  const cAdmin = resolveTenantFromLocation({
    hostname: "os.hanabok.org",
    pathname: "/c/church-a/admin",
    search: "",
  });
  assert.equal(cAdmin.churchId, "church-a");
  assert.equal(cAdmin.routeKind, "church-admin");

  const approvals = resolveTenantFromLocation({
    hostname: "os.hanabok.org",
    pathname: "/c/church-a/approvals",
    search: "",
  });
  assert.equal(approvals.churchId, "church-a");
  assert.equal(approvals.moduleId, "approvals");
  assert.equal(approvals.routeKind, "module");

  assert.equal(
    tenantCollectionPath({ id: "church-a", mode: "unified" }, "documents"),
    "churches/church-a/documents",
  );
  assert.throws(() => tenantCollectionPath({ id: "../evil", mode: "unified" }, "documents"));
});

test("부서별 역할 범위 격리: 교육부 회계와 선교부 결재자 겸임 시 권한이 섞이지 않는다", () => {
  const rolesMap = new Map(DEFAULT_ROLES_TEMPLATE.map((r) => [r.id, r]));
  const access = {
    uid: "u-dual",
    active: true,
    memberId: "m-1",
    roles: ["FINANCE"],
    departmentIds: ["education", "mission"],
    roleAssignments: [
      { roleId: "accountant", departmentId: "education" },
      { roleId: "approver", departmentId: "mission" },
    ],
  };

  assert.equal(hasChurchPermission(access, rolesMap, "erp.budget.write", "education"), true);
  assert.equal(hasChurchPermission(access, rolesMap, "erp.budget.write", "mission"), false);
  assert.equal(hasChurchPermission(access, rolesMap, "erp.approval.decide", "mission"), true);
  assert.equal(hasChurchPermission(access, rolesMap, "erp.approval.decide", "education"), false);
});

test("가상 교회 A·B 격리, 소속 중지, 공용 루트 access 폴백 차단을 검증한다", async () => {
  const store = new MemoryFirestoreStore();
  const verifyToken = makeFakeVerifier({
    "tok-platform": { uid: "u-platform", email: "root@hanabok.org" },
    "tok-a-only": { uid: "u-a-only", email: "a@church-a.org" },
    "tok-both": { uid: "u-both", email: "both@hanabok.org" },
  });

  // 1) 최초 최고관리자 1회 부트스트랩 + 중복 부트스트랩 차단
  const boot1 = await handleBootstrapAdmin({
    request: jsonReq("https://os.hanabok.org/api/admin/bootstrap", "POST", "tok-platform", {
      secret: "super-secret-once",
      displayName: "하나복 최고관리자",
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(boot1.status, 201);

  const boot2 = await handleBootstrapAdmin({
    request: jsonReq("https://os.hanabok.org/api/admin/bootstrap", "POST", "tok-a-only", {
      secret: "super-secret-once",
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(boot2.status, 409);

  // 2) 가상 교회 A, B 생성
  const resA = await handleCreateChurch({
    request: jsonReq("https://os.hanabok.org/api/admin/churches", "POST", "tok-platform", {
      churchId: "church-a",
      name: "가상 A교회",
      initialAdminEmail: "a@church-a.org",
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(resA.status, 201);
  const { invitation: invA } = await resA.json();

  const resB = await handleCreateChurch({
    request: jsonReq("https://os.hanabok.org/api/admin/churches", "POST", "tok-platform", {
      churchId: "church-b",
      name: "가상 B교회",
      initialAdminEmail: "both@hanabok.org",
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(resB.status, 201);
  const { invitation: invB } = await resB.json();

  // 플랫폼 운영자 목록 확인
  const listRes = await handleListChurches({
    request: jsonReq("https://os.hanabok.org/api/admin/churches", "GET", "tok-platform"),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal((await listRes.json()).churches.length, 2);

  // 3) 각 최초 관리자 초대 수락
  const accA = await handleAcceptInvitation(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/invitations/accept", "POST", "tok-a-only", {
        inviteId: invA.id,
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
  );
  assert.equal(accA.status, 200);

  const accB = await handleAcceptInvitation(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-b/invitations/accept", "POST", "tok-both", {
        inviteId: invB.id,
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-b",
  );
  assert.equal(accB.status, 200);

  // u-both를 A교회 일반 교인으로도 등록
  const grantBothInA = await handleUpdateChurchAccess(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-both", "PUT", "tok-a-only", {
        active: true,
        roleAssignments: [{ roleId: "member", departmentId: "education" }],
        reason: "겸임 성도 등록",
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "u-both",
  );
  assert.equal(grantBothInA.status, 200);

  // 4) 공용 루트 `access/u-a-only`가 존재해도 B교회 접근은 절대 허용되지 않음
  await store.setDoc("access/u-a-only", { active: true, roles: ["CHURCH_ADMIN"] });
  assert.equal(await getChurchAccess(store, "church-b", "u-a-only"), null);

  // A교회 관리자가 B교회 관리자 API 직접 요청 -> 403 거부
  const crossAdmin = await handleChurchAdminOverview(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-b/admin/overview", "GET", "tok-a-only"),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-b",
  );
  assert.equal(crossAdmin.status, 403);

  // 플랫폼 운영자도 B교회 소속이 없으면 B교회 내부 관리/파일 접근 거부
  const platformIntoB = await handleChurchAdminOverview(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-b/admin/overview", "GET", "tok-platform"),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-b",
  );
  assert.equal(platformIntoB.status, 403);

  // A교회 관리자가 B교회 파일 Presign 요청 -> 403 거부
  const crossPresign = await onPresignPost({
    request: jsonReq("https://os.hanabok.org/api/storage/presign", "POST", "tok-a-only", {
      churchId: "church-b",
      objectKey: "office/secret.docx",
      method: "GET",
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(crossPresign.status, 403);

  // 정상 A교회 파일 Presign -> 공용 버킷 접두사 강제 및 만료 상한 적용
  const okPresign = await onPresignPost({
    request: jsonReq("https://os.hanabok.org/api/storage/presign", "POST", "tok-a-only", {
      churchId: "church-a",
      objectKey: "office/plan.docx",
      method: "GET",
      expiresInSeconds: 99999,
    }),
    env: TEST_ENV,
    store,
    verifyToken,
  });
  assert.equal(okPresign.status, 200);
  const presignBody = await okPresign.json();
  assert.equal(presignBody.objectKey, "churches/church-a/office/plan.docx");
  assert.ok(presignBody.url.includes(`X-Amz-Expires=${MAX_PRESIGN_EXPIRY_SECONDS}`));
  assert.throws(() => sanitizeAndScopeObjectKey("churches/church-b/office/x.pdf", "church-a", true));

  // 5) 교회 관리자 안전장치: 본인에게 재정 지급 확정 권한 직접 부여 차단
  const selfEscalate = await handleUpdateChurchAccess(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-a-only", "PUT", "tok-a-only", {
        active: true,
        roleAssignments: [
          { roleId: "church_admin", departmentId: null },
          { roleId: "payment_confirmer", departmentId: null },
        ],
        reason: "셀프 승격 시도",
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "u-a-only",
  );
  assert.equal(selfEscalate.status, 403);

  // 마지막 활성 교회 관리자 해제 차단
  const removeLastAdmin = await handleUpdateChurchAccess(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-a-only", "PUT", "tok-a-only", {
        active: false,
        roleAssignments: [],
        reason: "마지막 관리자 해제 시도",
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "u-a-only",
  );
  assert.equal(removeLastAdmin.status, 409);

  // 6) A교회에서 u-both 소속 중지 후에도 B교회는 정상 이용
  const suspendInA = await handleUpdateChurchAccess(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-both", "PUT", "tok-a-only", {
        active: false,
        roleAssignments: [],
        reason: "A교회 소속 중지",
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "u-both",
  );
  assert.equal(suspendInA.status, 200);
  assert.equal(await getChurchAccess(store, "church-a", "u-both"), null);
  assert.equal((await getChurchAccess(store, "church-b", "u-both"))?.active, true);
});

test("결재자 교체 후 이전 담당자 승인 차단, 동시 중복 승인 시 ERP 지급대기 1건 보장, 지급 확정 분리", async () => {
  const store = new MemoryFirestoreStore();
  const verifyToken = makeFakeVerifier({
    "tok-admin": { uid: "u-admin", email: "admin@church-a.org" },
    "tok-req": { uid: "u-req", email: "req@church-a.org" },
    "tok-old": { uid: "u-old-approver", email: "old@church-a.org" },
    "tok-new": { uid: "u-new-approver", email: "new@church-a.org" },
    "tok-pay": { uid: "u-payer", email: "pay@church-a.org" },
  });

  // 교회 A 및 사용자 초기화
  await store.setDoc("churches/church-a", { id: "church-a", name: "A교회", status: "active" });
  await store.setDoc("churches/church-a/access/u-admin", {
    uid: "u-admin",
    active: true,
    roles: ["CHURCH_ADMIN"],
    roleAssignments: [{ roleId: "church_admin", departmentId: null }],
  });
  await store.setDoc("churches/church-a/access/u-req", {
    uid: "u-req",
    active: true,
    roles: ["MEMBER"],
    roleAssignments: [{ roleId: "member", departmentId: "education" }],
  });
  await store.setDoc("churches/church-a/access/u-old-approver", {
    uid: "u-old-approver",
    active: true,
    roles: ["MEMBER"],
    roleAssignments: [{ roleId: "approver", departmentId: "education" }],
  });
  await store.setDoc("churches/church-a/access/u-new-approver", {
    uid: "u-new-approver",
    active: true,
    roles: ["MEMBER"],
    roleAssignments: [{ roleId: "approver", departmentId: "education" }],
  });
  await store.setDoc("churches/church-a/access/u-payer", {
    uid: "u-payer",
    active: true,
    roles: ["FINANCE"],
    roleAssignments: [{ roleId: "payment_confirmer", departmentId: "education" }],
  });

  // 결재선 정책 저장 (0~500,000원)
  const pol1 = await handleUpsertApprovalPolicy(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/approval-policies/p1", "PUT", "tok-admin", {
        name: "교육부 50만원 이하",
        docType: "EXPENSE",
        departmentId: "education",
        minAmount: 0,
        maxAmount: 500000,
        approverUids: ["u-old-approver"],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "p1",
  );
  assert.equal(pol1.status, 200);

  // 중복 구간 차단 (400,000~1,000,000원)
  const polOverlap = await handleUpsertApprovalPolicy(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/approval-policies/p2", "PUT", "tok-admin", {
        name: "중복 구간",
        docType: "EXPENSE",
        departmentId: "education",
        minAmount: 400000,
        maxAmount: 1000000,
        approverUids: ["u-new-approver"],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "p2",
  );
  assert.equal(polOverlap.status, 409);

  // 본인 결재 상신 차단
  const selfSubmit = await handleSubmitApproval(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/approvals", "POST", "tok-old", {
        title: "본인 결재 시도",
        docType: "EXPENSE",
        departmentId: "education",
        amount: 100000,
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
  );
  assert.equal(selfSubmit.status, 400);

  // 타 교회 문서 연결 차단
  const crossDocSubmit = await handleSubmitApproval(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/approvals", "POST", "tok-req", {
        title: "타 교회 문서 연결",
        docType: "EXPENSE",
        departmentId: "education",
        amount: 100000,
        sourceChurchId: "church-b",
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
  );
  assert.equal(crossDocSubmit.status, 403);

  // 정상 지출결의서 상신
  const submitOnce = (amount = 300000, docType = "EXPENSE") => handleSubmitApproval(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/approvals", "POST", "tok-req", {
        title: "교육부 여름성경학교 교재비",
        requestId: "h02", docType, departmentId: "education", amount,
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
  );
  assert.equal((await submitOnce(0)).status, 400);
  assert.equal((await submitOnce(1, "UNKNOWN")).status, 400);
  const subRes = await submitOnce();
  assert.equal(subRes.status, 201);
  const { approval } = await subRes.json();
  assert.ok(approval.id);
  assert.equal((await (await submitOnce("30만원")).json()).approval.id, approval.id);
  assert.equal((await submitOnce(200000)).status, 409);

  // 결재자 교체 (u-old-approver -> u-new-approver)
  const reassignRes = await handleReassignApproval(
    {
      request: jsonReq(
        `https://os.hanabok.org/api/churches/church-a/approvals/${approval.id}/reassign`,
        "POST",
        "tok-admin",
        { stepOrder: 1, newApproverUid: "u-new-approver", reason: "담당자 교체" },
      ),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    approval.id,
  );
  assert.equal(reassignRes.status, 200);

  // 이전 담당자가 열린 화면에서 승인 시도 -> 403 차단
  const staleApprove = await handleDecideApproval(
    {
      request: jsonReq(
        `https://os.hanabok.org/api/churches/church-a/approvals/${approval.id}/decision`,
        "POST",
        "tok-old",
        { decision: "APPROVE" },
      ),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    approval.id,
  );
  assert.equal(staleApprove.status, 403);

  // 새 결재자가 동시에 두 번 승인 요청 -> ERP 지급대기는 정확히 1건만 생성
  const [d1, d2] = await Promise.all([
    handleDecideApproval(
      {
        request: jsonReq(
          `https://os.hanabok.org/api/churches/church-a/approvals/${approval.id}/decision`,
          "POST",
          "tok-new",
          { decision: "APPROVE", comment: "승인1" },
        ),
        env: TEST_ENV,
        store,
        verifyToken,
      },
      "church-a",
      approval.id,
    ),
    handleDecideApproval(
      {
        request: jsonReq(
          `https://os.hanabok.org/api/churches/church-a/approvals/${approval.id}/decision`,
          "POST",
          "tok-new",
          { decision: "APPROVE", comment: "승인2" },
        ),
        env: TEST_ENV,
        store,
        verifyToken,
      },
      "church-a",
      approval.id,
    ),
  ]);
  const b1 = await d1.json();
  const b2 = await d2.json();
  assert.equal(Number(Boolean(b1.erpPaymentQueued)) + Number(Boolean(b2.erpPaymentQueued)), 1);

  const expenses = await store.listDocs("churches/church-a/expenses");
  assert.equal(expenses.length, 1);
  assert.equal(expenses[0].id, approval.id);
  assert.equal(expenses[0].data.status, "PAYMENT_PENDING");

  // 지급 확정은 재정 지급 확정 권한자만 가능 (교회 관리자는 거부)
  const adminConfirm = await handleConfirmPayment(
    {
      request: jsonReq(
        `https://os.hanabok.org/api/churches/church-a/erp/payments/${approval.id}/confirm`,
        "POST",
        "tok-admin",
      ),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    approval.id,
  );
  assert.equal(adminConfirm.status, 403);

  const confirmOnce = (body) => handleConfirmPayment(
    {
      request: jsonReq(
        `https://os.hanabok.org/api/churches/church-a/erp/payments/${approval.id}/confirm`,
        "POST",
        "tok-pay", body,
      ),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    approval.id,
  );
  const sourcePath = "churches/church-a/approvals/" + approval.id;
  const sourceRecord = (await store.getDoc(sourcePath)).data;
  for (const patch of [{status:"REJECTED"}, {erpPaymentExpenseId:"wrong"}, {amount:1}]) {
    await store.setDoc(sourcePath, {...sourceRecord,...patch});
    assert.equal((await confirmOnce()).status,409);
    assert.equal((await store.listDocs("churches/church-a/expenses"))[0].data.status,"PAYMENT_PENDING");
  }
  await store.setDoc(sourcePath,sourceRecord);
  assert.equal((await confirmOnce({amount:1})).status,400);
  const confirmations = await Promise.all([confirmOnce(),confirmOnce({amount:300000})]);
  assert.deepEqual(confirmations.map(r=>r.status).sort(), [200,409]);
  const payerConfirm = confirmations.find(r=>r.ok);
  assert.equal(payerConfirm.status, 200);
  assert.equal((await payerConfirm.json()).expense.status, "PAID");
});

test("교회별 커스텀 역할(운영위원·위원장·장로) 생성, 앱별 접근 제어, 결재 승인 권한 없는 사용자 임명 차단", async () => {
  const store = new MemoryFirestoreStore();
  const verifyToken = makeFakeVerifier({
    "tok-admin": { uid: "u-admin", email: "admin@church-a.org" },
    "tok-member": { uid: "u-member", email: "member@church-a.org" },
    "tok-comm": { uid: "u-comm", email: "comm@church-a.org" },
    "tok-chair": { uid: "u-chair", email: "chair@church-a.org" },
  });

  await store.setDoc("churches/church-a", { id: "church-a", name: "A교회", status: "active" });
  await store.setDoc("churches/church-a/access/u-admin", {
    uid: "u-admin",
    active: true,
    roles: ["CHURCH_ADMIN"],
    roleAssignments: [{ roleId: "church_admin", departmentId: null }],
  });

  // 1) 교회가 자체 용어로 역할 생성: 운영위원(Office+전자결재+ERP), 위원장(Office+전자결재+Members+결재승인)
  const rComm = await handleUpsertChurchRole(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/roles/committee_member", "PUT", "tok-admin", {
        name: "운영위원",
        description: "Office·전자결재·ERP 사용",
        permissions: ["office.read", "office.write", "erp.expense.create", "erp.budget.read", "erp.budget.write"],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "committee_member",
  );
  assert.equal(rComm.status, 200);

  const rChair = await handleUpsertChurchRole(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/roles/chair", "PUT", "tok-admin", {
        name: "위원장",
        description: "Office·전자결재·Members 사용 및 결재 승인 가능",
        permissions: [
          "office.read",
          "office.write",
          "erp.expense.create",
          "members.read",
          "members.write",
          "erp.approval.decide",
        ],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "chair",
  );
  assert.equal(rChair.status, 200);

  // 2) 성도 / 운영위원 / 위원장 권한 부여 후 앱별 접근 제어 검증
  const grantMember = await (
    await handleUpdateChurchAccess(
      {
        request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-member", "PUT", "tok-admin", {
          active: true,
          roleAssignments: [{ roleId: "member", departmentId: null }],
          reason: "성도 등록",
        }),
        env: TEST_ENV,
        store,
        verifyToken,
      },
      "church-a",
      "u-member",
    )
  ).json();

  const grantComm = await (
    await handleUpdateChurchAccess(
      {
        request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-comm", "PUT", "tok-admin", {
          active: true,
          roleAssignments: [{ roleId: "committee_member", departmentId: "education" }],
          reason: "운영위원 임명",
        }),
        env: TEST_ENV,
        store,
        verifyToken,
      },
      "church-a",
      "u-comm",
    )
  ).json();

  const grantChair = await (
    await handleUpdateChurchAccess(
      {
        request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/access/u-chair", "PUT", "tok-admin", {
          active: true,
          roleAssignments: [{ roleId: "chair", departmentId: "education" }],
          reason: "교육부 위원장 임명",
        }),
        env: TEST_ENV,
        store,
        verifyToken,
      },
      "church-a",
      "u-chair",
    )
  ).json();

  // 성도: Office + 전자결재만 가능
  assert.equal(canAccessModule(grantMember.access, "office"), true);
  assert.equal(canAccessModule(grantMember.access, "approvals"), true);
  assert.equal(canAccessModule(grantMember.access, "erp"), false);
  assert.equal(canAccessModule(grantMember.access, "members"), false);

  // 운영위원: Office + 전자결재 + ERP 가능, Members 불가
  assert.equal(canAccessModule(grantComm.access, "office"), true);
  assert.equal(canAccessModule(grantComm.access, "approvals"), true);
  assert.equal(canAccessModule(grantComm.access, "erp"), true);
  assert.equal(canAccessModule(grantComm.access, "members"), false);

  // 위원장: Office + 전자결재 + Members 가능, ERP 불가
  assert.equal(canAccessModule(grantChair.access, "office"), true);
  assert.equal(canAccessModule(grantChair.access, "approvals"), true);
  assert.equal(canAccessModule(grantChair.access, "erp"), false);
  assert.equal(canAccessModule(grantChair.access, "members"), true);

  // 3) 결재 승인 권한 없는 운영위원을 결재선 결재자로 임명 시도 -> 400 차단
  const badPolicy = await handleUpsertApprovalPolicy(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/approval-policies/p-bad", "PUT", "tok-admin", {
        name: "잘못된 결재선",
        docType: "EXPENSE",
        departmentId: "education",
        minAmount: 0,
        maxAmount: 100000,
        approverUids: ["u-comm"],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "p-bad",
  );
  assert.equal(badPolicy.status, 400);

  // 4) 결재 승인 권한 있는 위원장을 결재자로 임명 -> 200 성공
  const okPolicy = await handleUpsertApprovalPolicy(
    {
      request: jsonReq("https://os.hanabok.org/api/churches/church-a/admin/approval-policies/p-ok", "PUT", "tok-admin", {
        name: "교육부 위원장 결재선",
        docType: "EXPENSE",
        departmentId: "education",
        minAmount: 0,
        maxAmount: 100000,
        approverUids: ["u-chair"],
      }),
      env: TEST_ENV,
      store,
      verifyToken,
    },
    "church-a",
    "p-ok",
  );
  assert.equal(okPolicy.status, 200);
});

test("무료 로컬 모드 워크스페이스(.hanabok.json) 저장·불러오기 왕복 및 잘못된 파일 거부", () => {
  __resetLocalWorkspaceForTests();
  const ws = loadLocalWorkspace();
  assert.equal(ws.format, "hanabok-local-workspace");
  assert.ok(ws.members.items.length >= 1);
  assert.ok(ws.erp.payables.length >= 1);
  assert.ok(ws.approvals.length >= 1);
  assert.ok(ws.officeDocs.length >= 1);

  updateLocalWorkspace((draft) => {
    draft.workspaceName = "테스트 로컬 교회";
    draft.approvals.push({
      id: "apr-local-2",
      churchId: "local",
      title: "로컬 파일 저장 테스트 결의서",
      docType: "EXPENSE",
      departmentId: "education",
      amount: 50000,
      requesterUid: "local-user",
      policyId: "local-pol-1",
      policyVersion: 1,
      status: "APPROVED",
      currentStepIndex: 0,
      steps: [{ stepOrder: 1, approverUid: "local-approver", status: "APPROVED" }],
      erpPaymentExpenseId: "511",
    });
  });

  const json = serializeLocalWorkspace();
  const restored = parseLocalWorkspaceJson(json);
  assert.equal(restored.workspaceName, "테스트 로컬 교회");
  assert.equal(restored.approvals.some((a) => a.id === "apr-local-2"), true);
  assert.throws(() => parseLocalWorkspaceJson('{"invalid":true}'));
});

test(".hanabok AES-256-GCM 비밀번호 암호화, 복구 키 복호화, 오입력 및 파일 변조 탐지를 검증한다", async () => {
  const secretPayload = JSON.stringify({
    format: "hanabok-local-workspace",
    schemaVersion: 1,
    workspaceName: "은혜로컬교회",
    members: { items: [{ name: "홍길동", phone: "010-1111-2222" }] },
  });

  const { envelopeJson, recoveryKey } = await encryptLocalWorkspace(
    secretPayload,
    "my-church-pass-2026",
    { iterations: 10_000 },
  );

  // 평문이 암호화 봉투에 노출되지 않아야 함
  assert.equal(isEncryptedHanabokFile(envelopeJson), true);
  assert.equal(envelopeJson.includes("홍길동"), false);
  assert.equal(envelopeJson.includes("010-1111-2222"), false);
  assert.match(recoveryKey, /^HBK-[A-Z0-9]{4}-[A-Z0-9]{4}-[A-Z0-9]{4}-[A-Z0-9]{4}$/);

  // 1) 비밀번호로 정상 복호화
  const byPass = await decryptLocalWorkspace(envelopeJson, "my-church-pass-2026");
  assert.equal(byPass.unlockedBy, "password");
  assert.equal(byPass.plaintextJson, secretPayload);

  // 2) 비밀번호를 잊었을 때 복구 키로 복호화
  const byRecovery = await decryptLocalWorkspace(envelopeJson, recoveryKey);
  assert.equal(byRecovery.unlockedBy, "recovery");
  assert.equal(byRecovery.plaintextJson, secretPayload);

  // 3) 틀린 비밀번호 거부
  await assert.rejects(() => decryptLocalWorkspace(envelopeJson, "wrong-password"));

  // 4) 암호문 1글자 변조 시 GCM 인증 태그 검증으로 거부
  const parsed = JSON.parse(envelopeJson);
  parsed.ciphertext = (parsed.ciphertext[0] === "A" ? "B" : "A") + parsed.ciphertext.slice(1);
  await assert.rejects(() => decryptLocalWorkspace(JSON.stringify(parsed), "my-church-pass-2026"));
});
