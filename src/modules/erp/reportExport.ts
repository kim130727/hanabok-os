import type { Table } from "./financeReport";
export async function workbook(t: Table) {
  const { Workbook } = (await import("exceljs")).default;
  const wb = new Workbook();
  wb.creator = "ERP";
  wb.lastModifiedBy = "ERP";
  wb.created = new Date("2000-01-01T00:00:00Z");
  wb.modified = wb.created;
  const ws = wb.addWorksheet(t.title, {
    pageSetup: {
      paperSize: 9,
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });
  ws.addRows([[t.title], [t.caption], t.headers, ...t.rows]);
  ws.views = [{ state: "frozen", ySplit: 3 }];
  ws.columns.forEach((c) => (c.width = 22));
  ws.getRow(3).font = { bold: true };
  for (let i = 1; i <= 2; i++) ws.mergeCells(i, 1, i, t.headers.length);
  for (let i = 4; i <= ws.rowCount; i++)
    ws.getRow(i).eachCell((c) => {
      if (typeof c.value === "number") c.numFmt = "#,##0";
    });
  return wb.xlsx.writeBuffer();
}
// Only the selected table enters the print document. No hidden ERP DOM,
// navigation, free-text comments or application data are copied into it.
export function preview(t: Table) {
  const w = window.open("", "_blank");
  if (!w) throw Error("인쇄 미리보기 창을 허용하세요.");
  w.opener = null;
  const doc = w.document;
  doc.documentElement.lang = "ko";
  doc.title = t.title;
  const style = doc.createElement("style");
  style.textContent =
    "@page{size:A4 landscape;margin:14mm}body{font:14px sans-serif;color:#15213b;padding:16px}table{border-collapse:collapse;width:100%;table-layout:fixed}td,th{border:1px solid #a8b3c6;padding:7px;overflow-wrap:anywhere;text-align:right}th{background:#edf2fa}td:first-child{text-align:left}tr{break-inside:avoid}@media print{button{display:none}body{padding:0;font-size:10pt}}";
  doc.head.append(style);
  const add = (tag: string, text: string, parent: HTMLElement = doc.body) => {
    const el = doc.createElement(tag);
    el.textContent = text;
    parent.append(el);
    return el;
  };
  add("button", "A4 인쇄 · PDF로 저장").onclick = () => w.print();
  add("h1", t.title);
  add("p", t.caption);
  const table = add("table", "");
  for (const [n, rows] of [[t.headers], t.rows].entries()) {
    const group = add(n ? "tbody" : "thead", "", table);
    for (const row of rows) {
      const tr = add("tr", "", group);
      for (const cell of row)
        add(n ? "td" : "th", typeof cell === "number" ? cell.toLocaleString("ko-KR") : cell, tr);
    }
  }
}
