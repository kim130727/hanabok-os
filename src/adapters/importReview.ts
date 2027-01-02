import { reviewCsv } from "../modules/members/importBatch";

// Only the manual local port accepts files. Never upload or recalculate a workbook.
export async function reviewImport(
  file: File,
  id: number,
  existing: Parameters<typeof reviewCsv>[2],
) {
  if (!/\.xlsx$/i.test(file.name)) return reviewCsv(file, id, existing);
  const { Workbook } = (await import("exceljs")).default;
  const book = new Workbook();
  try {
    await book.xlsx.load(await file.arrayBuffer());
  } catch {
    throw new Error("XLSX 파일을 읽을 수 없습니다.");
  }
  const sheets = book.worksheets.filter((s) => s.actualRowCount);
  const sheet = sheets[0];
  if (sheets.length !== 1 || sheet.state !== "visible")
    throw new Error("표시된 명부 시트 한 개가 필요합니다.");
  const lines: string[] = [];
  let count = 0;
  sheet.eachRow((row, n) => {
    if (row.hidden) throw new Error(n + "행 숨김을 해제하세요.");
    const cells: string[] = [];
    row.eachCell((cell, c) => {
      if (
        cell.isMerged ||
        c > 7 ||
        sheet.getColumn(c).hidden ||
        (typeof cell.value !== "string" && typeof cell.value !== "number") ||
        /[\r\n]/.test(cell.text)
      )
        throw new Error(n + "행 " + c + "열을 일반 텍스트로 확인하세요.");
      if (typeof cell.value === "number")
        throw new Error(
          n + "행 " + c + "열은 앞자리 0을 확인하고 텍스트로 변환하세요.",
        );
      cells[c - 1] = '"' + cell.text.replaceAll('"', '""') + '"';
    });
    if (cells.some((v) => v.slice(1, -1).trim())) {
      count++;
      lines[n - 1] = cells.join(",");
    }
  });
  const result = await reviewCsv(
    new File([lines.join("\n")], "sheet.csv"),
    id,
    existing,
  );
  if (result.batch.summary.total_rows !== count - 1)
    throw new Error("원본과 검사 행 수가 다릅니다.");
  result.batch.filename = file.name;
  return result;
}
