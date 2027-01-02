const { chromium } = require("playwright");
const assert = require("node:assert/strict");
async function main() {
  const { createServer } = await import("vite");
  const server = await createServer({
    logLevel: "error",
    plugins: [
      {
        name: "measure-erp",
        enforce: "pre",
        transform(code, id) {
          if (!id.endsWith("/modules/erp/expenseAmounts.ts")) return;
          return code.replace(
            "export function expenseAmounts(body: Record<string, unknown>) {",
            (m) =>
              m +
              "globalThis.erpAmountsCalls=(globalThis.erpAmountsCalls??0)+1;",
          );
        },
      },
    ],
    server: { host: "127.0.0.1", port: 19438, strictPort: true, hmr: false },
  });
  let browser;
  try {
    await server.listen();
    const origin = "http://127.0.0.1:19438";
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
        await page.goto(origin + "/tests/expense-review.html", {
          timeout: 60000,
        });
        const section = page.getByRole("region", { name: "지출 미리보기" });
        const choose = (label, v) =>
          page
            .getByRole("combobox", { name: label, exact: true })
            .selectOption(v);
        await choose("교회 선택", "B");
        await choose("회계연도", "2028");
        await choose("담당 부서", "4");
        await section.getByText(/2028 회계연도.*8.*예배부/).waitFor();
        await choose("담당 부서", "3");
        await page.getByText("기존 수동 ERP", { exact: true }).click();
        const draft = page.getByPlaceholder("지출 건명 *");
        await draft.fill("MANUAL-SYNTH");
        await page.getByText("기존 수동 ERP", { exact: true }).click();
        await section.getByLabel("지출 제목").fill("  교재 신청  ");
        await choose("1행 지출 과목", "101");
        await page.getByLabel("1행 금액").fill("200,000");
        await button("항목 추가").click();
        await choose("2행 지출 과목", "102");
        const amount = page.getByLabel("2행 금액");
        await amount.fill("15만원");
        await button("합계 검토").click();
        const total = section.getByText("2개 항목 · 합계 350,000원 · 미저장");
        await total.waitFor();
        assert.deepEqual(
          JSON.parse(await page.locator("#contract").textContent()),
          { totalKrw: 350000, lineCount: 2 },
        );
        assert.ok(
          await section.evaluate((s) => s.scrollWidth <= s.clientWidth),
        );
        await amount.fill("0");
        assert.equal(await total.count(), 0);
        await button("합계 검토").click();
        await section.getByText(/2행 금액을/).waitFor();
        await amount.fill("150000");
        await choose("2행 지출 과목", "101");
        await button("합계 검토").click();
        await section.getByText(/중복/).waitFor();
        await choose("2행 지출 과목", "102");
        await button("합계 검토").evaluate((b) => {
          b.click();
          b.click();
        });
        await total.waitFor();
        await button("검토 취소").click();
        assert.equal(await total.count(), 0);
        assert.equal(await page.getByLabel("지출 제목").inputValue(), "");
        assert.equal(await draft.inputValue(), "MANUAL-SYNTH");
        const calls = () => page.evaluate(() => globalThis.erpAmountsCalls);
        assert.equal(await calls(), 2);
        await button("비활성 시험").click();
        await section.waitFor({ state: "detached" });
        assert.equal(await calls(), 2);
        await button("기존 원장 대조").click();
        const counts = JSON.parse(await page.locator("#counts").textContent());
        assert.deepEqual(counts, {
          post: 0,
          writes: 0,
          payment: 0,
          decision: 0,
          draft: 0,
          submit: 0,
          unchanged: true,
        });
        assert.equal(writes, 0);
        console.log(
          width,
          "E1 350000 / 2 lines, errors corrected, cancel, manual preserved, disabled delta 0",
          counts,
        );
      } catch (e) {
        console.error((await page.locator("body").innerText()).slice(0, 300));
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
  console.error(e.message.slice(0, 430));
  process.exitCode = 1;
});
