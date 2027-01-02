const { chromium } = require("playwright");
const assert = require("node:assert/strict");
const ExcelJS = require("exceljs");
async function smoke() {
  const { createServer } = await import("vite");
  const server = await createServer({
    logLevel: "error",
    server: { host: "127.0.0.1", port: 19436, strictPort: true, hmr: false },
  });
  let browser;
  try {
    await server.listen();
    const origin = "http://127.0.0.1:19436";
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
    const book = new ExcelJS.Workbook();
    book.addWorksheet("명부").addRows([
      ["member_no", "name"],
      ["X001", "합성하나"],
      ["X002", "합성둘"],
    ]);
    const buffer = Buffer.from(await book.xlsx.writeBuffer());
    for (const width of [1280, 390]) {
      const context = await browser.newContext({
        viewport: { width, height: 880 },
        serviceWorkers: "block",
      });
      await context.route("**/*", (route) =>
        new URL(route.request().url()).origin === origin
          ? route.continue()
          : route.abort(),
      );
      const page = await context.newPage();
      page.on("pageerror", (e) => console.error(e.message.slice(0, 140)));
      page.setDefaultTimeout(20000);
      try {
        await page.goto(origin + "/c/local/members", {
          waitUntil: "domcontentloaded",
          timeout: 45000,
        });
        const file = page.locator('input[type=file][accept*="csv"]').first();
        await file.waitFor({ state: "attached", timeout: 60000 });
        const data =
          width === 390
            ? {
                name: "test.csv",
                mimeType: "text/csv",
                buffer: Buffer.from(
                  "member_no,name\nX001,합성하나\nX002,합성둘",
                ),
              }
            : {
                name: "test.xlsx",
                mimeType:
                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                buffer,
              };
        await file.setInputFiles(data);
        await page
          .getByText(/전체 2.*신규 2/)
          .first()
          .waitFor();
        await page.getByRole("button", { name: "반영", exact: true }).click();
        await page
          .getByText(/반영 완료.*신규 2건/)
          .first()
          .waitFor();
        await file.setInputFiles(data);
        await page
          .getByText(/신규 0.*중복 2/)
          .first()
          .waitFor();
        console.log(width, "local", data.name, "2 applied, replay 0");
        const html = await server.transformIndexHtml(
          "/review.html",
          `<!doctype html><html><body><main></main><script type="module">
 import {createElement as h} from "react"
 import {createRoot} from "react-dom/client"
 import {ToolMenu,ImportReview} from "/src/agent/Review.tsx"
 import {fixture} from "/tests/agent-fixture.mjs"
 const f=fixture(), review=f.review(),root=createRoot(document.querySelector("main"))
 const draw=()=>{const props={executor:f.ex,context:f.ctx}; root.render(h("section",{},h(ToolMenu,{...props,open:()=>{}}),h(ImportReview,{...props,review,submit:async c=>{const r=await f.run(c);if(r.status!=="succeeded")throw Error(); f.enabled.clear();draw()}}),h("output",{},String(f.storage.size))))}
 draw()
 </script></body></html>`,
        );
        await page.route(origin + "/review.html", (r) =>
          r.fulfill({ contentType: "text/html", body: html }),
        );
        await page.goto(origin + "/review.html");
        await page.getByText(/신규 2건/).waitFor();
        assert.equal(await page.locator("nav button").count(), 1);
        assert.equal(await page.locator("output").innerText(), "0");
        await page.getByRole("button", { name: "선택 행 등록 승인" }).click();
        await page.locator("output").filter({ hasText: "2" }).waitFor();
        assert.equal(await page.locator("button").count(), 0);
        console.log(width, "review 0 -> 2, disabled 0 buttons");
      } catch (e) {
        console.error((await page.locator("body").innerText()).slice(0, 450));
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
smoke().catch((e) => {
  console.error(e.message.slice(0, 440));
  process.exitCode = 1;
});
