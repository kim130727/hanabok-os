import test from "node:test";
import assert from "node:assert/strict";
import { resolveTenantFromLocation, isValidChurchId } from "../src/tenant/registry.ts";

test("경로 /c/:churchId/:module 에서 교회 ID와 모듈을 우선 식별한다", () => {
  const res = resolveTenantFromLocation({
    hostname: "app.hanabok.org",
    pathname: "/c/saenuree3/erp",
    search: "?church=other",
  });
  assert.equal(res.churchId, "saenuree3");
  assert.equal(res.source, "path");
  assert.equal(res.moduleId, "erp");
});

test("쿼리 ?church=:churchId 에서 교회 ID를 식별한다", () => {
  const res = resolveTenantFromLocation({
    hostname: "app.hanabok.org",
    pathname: "/",
    search: "?church=grace-church&module=members",
  });
  assert.equal(res.churchId, "grace-church");
  assert.equal(res.source, "query");
  assert.equal(res.moduleId, "members");
});

test("서브도메인 {churchId}.hanabok.org 에서 교회 ID를 식별한다", () => {
  const res = resolveTenantFromLocation({
    hostname: "saenuree3.hanabok.org",
    pathname: "/office",
    search: "",
  });
  assert.equal(res.churchId, "saenuree3");
  assert.equal(res.source, "subdomain");
  assert.equal(res.moduleId, "office");
});

test("예약 서브도메인(app, www)과 pages.dev / workers.dev 기본 도메인은 교회 ID로 오인하지 않는다", () => {
  const appHost = resolveTenantFromLocation({
    hostname: "app.hanabok.org",
    pathname: "/",
    search: "",
  });
  assert.equal(appHost.churchId, null);
  assert.equal(appHost.source, "none");

  const pagesHost = resolveTenantFromLocation({
    hostname: "hanabok-os.pages.dev",
    pathname: "/",
    search: "",
  });
  assert.equal(pagesHost.churchId, null);

  const workersHost = resolveTenantFromLocation({
    hostname: "hanabok-os.example.workers.dev",
    pathname: "/",
    search: "",
  });
  assert.equal(workersHost.churchId, null);
});

test("교회 ID 유효성 검사가 경로 탐색 문자를 차단한다", () => {
  assert.equal(isValidChurchId("saenuree3"), true);
  assert.equal(isValidChurchId("church-01"), true);
  assert.equal(isValidChurchId("../admin"), false);
  assert.equal(isValidChurchId("UPPER"), false);
  assert.equal(isValidChurchId("a"), false);
});

test("교회 기본 주소와 알 수 없는 모듈은 카드 홈을 연다", () => {
  for (const pathname of ["/c/demo", "/c/demo/", "/c/demo/unknown", "/"]) {
    const route = resolveTenantFromLocation({ hostname: "localhost", pathname, search: "" }, "demo");
    assert.equal(route.churchId, "demo");
    assert.equal(route.moduleId, null);
  }
});

import { onRequestGet as lookup } from "../functions/api/church-lookup.ts";

test("공용 OS 주소와 로그인 화면은 교회 목록 없이 선택한 앱을 유지한다", () => {
  const url = { hostname: "os.hanabok.org", pathname: "/", search: "" };
  assert.equal(resolveTenantFromLocation(url).churchId, null);
  const login = resolveTenantFromLocation({ ...url, pathname: "/login", search: "?module=members" }, "demo");
  assert.equal(login.churchId, null);
  assert.equal(login.moduleId, "members");
});

test("교회 검색은 정확히 일치하는 한 교회의 코드만 돌려준다", async () => {
  const env = { TENANT_PUBLIC_JSON: JSON.stringify([
    { id: "east", name: "은혜교회" }, { id: "west", name: "은혜교회" }, { id: "north", name: "사랑교회" },
  ]) };
  const find = name => lookup({ request: new Request("https://example.org/api/church-lookup?name=" + encodeURIComponent(name)), env });
  assert.equal(find("교회").status, 404);
  assert.equal(find("은혜교회").status, 409);
  assert.deepEqual(await find("사랑교회").json(), { id: "north" });
  assert.deepEqual(await find("EAST").json(), { id: "east" });
});
