const { chromium } = require("playwright");
const assert = require("node:assert/strict");
async function main() {
  const { createServer } = await import("vite");
  const server = await createServer({
    logLevel: "error",
    server: { host: "127.0.0.1", port: 19437, strictPort: true, hmr: false },
  });
  let browser;
  try {
    await server.listen();
    const origin = "http://127.0.0.1:19437";
    browser = await chromium.launch({
      channel: "chrome",
      headless: true,
      args: [
        "--disable-background-networking",
        "--disable-sync",
        "--no-first-run",
      ],
    });
    console.log("Chrome", browser.version());
    for (const width of [1280, 390]) {
      const context = await browser.newContext({
        viewport: { width, height: 900 },
        serviceWorkers: "block",
      });
      let writes = 0;
      await context.route("**/*", (route) => {
        const r = route.request();
        if (!["GET", "HEAD"].includes(r.method())) {
          writes++;
          return route.abort();
        }
        return new URL(r.url()).origin === origin
          ? route.continue()
          : route.abort();
      });
      const page = await context.newPage();
      page.setDefaultTimeout(25000);
      page.on("pageerror", (e) => console.error(e.message.slice(0, 130)));
      const button = (name) => page.getByRole("button", { name, exact: true });
      try {
        await page.goto(origin + "/tests/office-review.html", {
          timeout: 60000,
        });
        await page.getByRole("combobox").selectOption("meeting");
        await button("필드 검토").click();
        await page.getByRole("alert").filter({ hasText: "회의명" }).waitFor();
        await page.getByLabel(/회의명/).fill("회의 & <테스트>");
        await page.getByLabel(/일자/).fill("2027-02-29");
        await button("필드 검토").click();
        await page.getByRole("alert").filter({ hasText: "일자" }).waitFor();
        await page.getByLabel(/일자/).fill("2028-02-29");
        await page.locator("textarea").fill("앞  공백\n둘째 줄");
        await button("필드 검토").click();
        await page.getByText(/부서 · 기본값 · 위원회/).waitFor();
        const create = button("DOCX 사본 생성");
        await create.evaluate((b) => {
          b.click();
          b.click();
        });
        const done = page.getByText(/재개봉 및 값 대조 완료/);
        await done.waitFor();
        const size = await done.innerText();
        assert.ok(
          await page.evaluate(
            () => document.documentElement.scrollWidth <= innerWidth,
          ),
        );
        await button("탭 변경").click();
        await page.getByText(/탭 변경 · 다시/).waitFor();
        assert.equal(await create.count(), 0);
        assert.equal(await page.getByLabel(/회의명/).inputValue(), "");
        await button("원본 대조").click();
        const observed = JSON.parse(await page.getByText(/"same"/).innerText());
        assert.deepEqual(observed, {
          same: true,
          autoSave: 0,
          saveDocumentBytes: 0,
          uploadDocument: 0,
          writes: 0,
          builds: 1,
        });
        assert.equal(writes, 0);
        assert.equal(await page.getByTestId("editor").innerText(), "원본 유지");
        console.log(width, size, observed);
        await page.goto(origin + "/c/local/office", { timeout: 60000 });
        await button("새 문서 만들기").first().click();
        await page.getByRole("dialog", { name: "새 문서 만들기" }).waitFor();
        await button("새 문서 창 닫기").click();
        console.log(width, "manual dialog OK");
      } catch (e) {
        console.error((await page.locator("body").innerText()).slice(0, 330));
        throw e;
      } finally {
        await context.close();
      }
    }
  } finally {
    await browser?.close();
    await server.close();
  }
}
main().catch((e) => {
  console.error(e.message.slice(0, 390));
  process.exitCode = 1;
});
