/**
 * XLSX OOXML 워크북 변환 어댑터 (`exceljs` 동적 로딩).
 * BetterOffice XLSX 0.6.1 SDK가 런타임 명령으로 노출하지 않는
 * 틀 고정(XLSX-341~344), 자동 필터(XLSX-255/260), 열 정렬(XLSX-251/252/254),
 * 인쇄 페이지 설정(XLSX-353/356)을 실제 SpreadsheetML에 반영한다.
 */

export type XlsxTransformAction =
  | { kind: "freeze"; mode: "topRow" | "firstColumn" | "none" }
  | { kind: "autoFilter"; enabled: boolean }
  | { kind: "sortColumn"; colIndex: number; direction: "asc" | "desc"; hasHeader?: boolean }
  | {
      kind: "sortMultiColumn";
      primaryCol: number;
      primaryDir: "asc" | "desc";
      secondaryCol: number;
      secondaryDir: "asc" | "desc";
      hasHeader?: boolean;
    }
  | { kind: "toggleGridLines"; show: boolean }
  | { kind: "removeDuplicates"; colIndex: number; hasHeader?: boolean }
  | { kind: "conditionalHighlight"; rule: "negativeOrExcess" | "clear" }
  | { kind: "duplicateSheet" }
  | { kind: "dataValidationList"; colIndex: number; options: string[]; hasHeader?: boolean }
  | { kind: "printTitleRows"; rows: string | null }
  | { kind: "sheetProtection"; protected: boolean }
  | { kind: "trimWhitespace" }
  | { kind: "removeEmptyRows" }
  | { kind: "appendSummaryRow" }
  | { kind: "autoFitColumns" }
  | { kind: "unhideAllRowsAndColumns" }
  | { kind: "sheetTabColor"; argb: string | null }
  | { kind: "createGroupSummarySheet"; groupCol?: number; valueCol?: number }
  | { kind: "defineNamedRange"; name: string; range?: string }
  | { kind: "setCellNote"; cellRef: string; note: string | null }
  | { kind: "appendStatusFormulaColumn"; valueCol?: number; threshold?: number; headerTitle?: string }
  | { kind: "appendLookupFormulaRow"; keyCol?: number; valueCol?: number; lookupKey?: string }
  | { kind: "appendStatsSummaryBlock"; valueCol?: number }
  | { kind: "appendTextNormalizedColumn"; sourceCol?: number; headerTitle?: string }
  | { kind: "appendDateAuditRow"; dateIso?: string }
  | { kind: "appendJoinedTagColumn"; colA?: number; colB?: number; delimiter?: string }
  | { kind: "appendWorkdayScheduleRow"; startIso?: string; endIso?: string }
  | { kind: "appendLoanPmtSummary"; principal?: number; annualRate?: number; months?: number }
  | { kind: "applyReportTableStyle" }
  | { kind: "groupDetailRows"; startRow?: number; endRow?: number }
  | { kind: "appendVarianceCheckColumn"; actualCol?: number; budgetCol?: number }
  | { kind: "fillDownColumn"; colIndex?: number }
  | { kind: "appendUniqueListColumn"; sourceCol?: number }
  | { kind: "pageSetup"; orientation: "landscape" | "portrait"; fitToWidth: 0 | 1 };

function colIndexToLetter(index: number): string {
  let n = Math.max(1, index);
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function comparableCellValue(val: unknown): number | string {
  if (val === null || val === undefined) return "";
  if (typeof val === "number") return val;
  if (typeof val === "boolean") return val ? 1 : 0;
  if (val instanceof Date) return val.getTime();
  if (typeof val === "object") {
    const obj = val as { result?: unknown; text?: unknown };
    if (obj.result !== undefined) return comparableCellValue(obj.result);
    if (typeof obj.text === "string") return obj.text;
  }
  return String(val);
}

export async function transformXlsxWorkbook(
  bytes: Uint8Array,
  action: XlsxTransformAction,
  sheetIndex = 0,
): Promise<Uint8Array> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const input = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  await wb.xlsx.load(input as ArrayBuffer);

  const ws = wb.worksheets[sheetIndex] ?? wb.worksheets[0];
  if (!ws) throw new Error("변환할 워크시트를 찾을 수 없습니다.");

  if ((action.kind === "sortColumn" || action.kind === "sortMultiColumn") && ws.model.merges?.length)
    throw new Error("병합된 셀이 있어 정렬할 수 없습니다. 먼저 병합을 해제하세요.");

  if (action.kind === "freeze") {
    if (action.mode === "topRow") {
      ws.views = [{ state: "frozen", ySplit: 1 }];
    } else if (action.mode === "firstColumn") {
      ws.views = [{ state: "frozen", xSplit: 1 }];
    } else {
      ws.views = [{ state: "normal" }];
    }
  } else if (action.kind === "autoFilter") {
    if (action.enabled) {
      const colCount = Math.max(1, ws.columnCount || 5);
      ws.autoFilter = `A1:${colIndexToLetter(colCount)}1`;
    } else {
      ws.autoFilter = undefined;
    }
  } else if (action.kind === "sortColumn") {
    const hasHeader = action.hasHeader ?? true;
    const startRow = hasHeader ? 2 : 1;
    const lastRow = ws.rowCount;
    const maxCol = Math.max(action.colIndex, ws.columnCount);

    if (lastRow >= startRow) {
      const rowsData: Array<{ key: number | string; values: unknown[] }> = [];
      for (let r = startRow; r <= lastRow; r++) {
        const row = ws.getRow(r);
        const vals: unknown[] = [];
        let hasAny = false;
        for (let c = 1; c <= maxCol; c++) {
          const v = row.getCell(c).value;
          if (v !== null && v !== undefined && v !== "") hasAny = true;
          vals.push(v);
        }
        if (!hasAny) continue;
        rowsData.push({
          key: comparableCellValue(vals[action.colIndex - 1]),
          values: vals,
        });
      }

      const dir = action.direction === "asc" ? 1 : -1;
      rowsData.sort((a, b) => {
        if (typeof a.key === "number" && typeof b.key === "number") {
          return (a.key - b.key) * dir;
        }
        return String(a.key).localeCompare(String(b.key), "ko", { numeric: true }) * dir;
      });

      for (let i = 0; i < rowsData.length; i++) {
        const targetRow = ws.getRow(startRow + i);
        const vals = rowsData[i].values;
        for (let c = 1; c <= maxCol; c++) {
          targetRow.getCell(c).value = vals[c - 1] as never;
        }
        targetRow.commit();
      }
    }
  } else if (action.kind === "sortMultiColumn") {
    const hasHeader = action.hasHeader ?? true;
    const startRow = hasHeader ? 2 : 1;
    const lastRow = ws.rowCount;
    const maxCol = Math.max(action.primaryCol, action.secondaryCol, ws.columnCount);

    if (lastRow >= startRow) {
      const rowsData: Array<{ k1: number | string; k2: number | string; values: unknown[] }> = [];
      for (let r = startRow; r <= lastRow; r++) {
        const row = ws.getRow(r);
        const vals: unknown[] = [];
        let hasAny = false;
        for (let c = 1; c <= maxCol; c++) {
          const v = row.getCell(c).value;
          if (v !== null && v !== undefined && v !== "") hasAny = true;
          vals.push(v);
        }
        if (!hasAny) continue;
        rowsData.push({
          k1: comparableCellValue(vals[action.primaryCol - 1]),
          k2: comparableCellValue(vals[action.secondaryCol - 1]),
          values: vals,
        });
      }

      const cmp = (a: number | string, b: number | string, dir: "asc" | "desc") => {
        const sign = dir === "asc" ? 1 : -1;
        if (typeof a === "number" && typeof b === "number") return (a - b) * sign;
        return String(a).localeCompare(String(b), "ko", { numeric: true }) * sign;
      };

      rowsData.sort(
        (a, b) => cmp(a.k1, b.k1, action.primaryDir) || cmp(a.k2, b.k2, action.secondaryDir),
      );

      for (let i = 0; i < rowsData.length; i++) {
        const targetRow = ws.getRow(startRow + i);
        const vals = rowsData[i].values;
        for (let c = 1; c <= maxCol; c++) {
          targetRow.getCell(c).value = vals[c - 1] as never;
        }
        targetRow.commit();
      }
    }
  } else if (action.kind === "toggleGridLines") {
    const existing = ws.views && ws.views.length > 0 ? ws.views[0] : { state: "normal" as const };
    ws.views = [{ ...existing, showGridLines: action.show }];
  } else if (action.kind === "removeDuplicates") {
    const hasHeader = action.hasHeader ?? true;
    const startRow = hasHeader ? 2 : 1;
    const seen = new Set<string>();
    const rowsToRemove: number[] = [];
    for (let r = startRow; r <= ws.rowCount; r++) {
      const key = String(comparableCellValue(ws.getRow(r).getCell(action.colIndex).value)).trim();
      if (!key) continue;
      if (seen.has(key)) rowsToRemove.push(r);
      else seen.add(key);
    }
    for (let i = rowsToRemove.length - 1; i >= 0; i--) {
      ws.spliceRows(rowsToRemove[i], 1);
    }
  } else if (action.kind === "conditionalHighlight") {
    if (action.rule === "clear") {
      ws.removeConditionalFormatting({});
    } else {
      const lastCol = colIndexToLetter(Math.max(5, ws.columnCount || 5));
      const lastRow = Math.max(50, ws.rowCount + 10);
      const ref = `A2:${lastCol}${lastRow}`;
      ws.addConditionalFormatting({
        ref,
        rules: [
          {
            type: "cellIs",
            operator: "lessThan",
            formulae: [0],
            priority: 1,
            style: {
              fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFEE2E2" } },
              font: { color: { argb: "FFB91C1C" }, bold: true },
            },
          },
          {
            type: "containsText",
            operator: "containsText",
            text: "초과",
            priority: 2,
            style: {
              fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFEE2E2" } },
              font: { color: { argb: "FFB91C1C" }, bold: true },
            },
          },
        ],
      });
    }
  } else if (action.kind === "duplicateSheet") {
    let baseName = `${ws.name.slice(0, 24)}_복사본`;
    let n = 2;
    while (wb.getWorksheet(baseName)) {
      baseName = `${ws.name.slice(0, 22)}_복사${n++}`;
    }
    const copyWs = wb.addWorksheet(baseName, {
      views: ws.views ? ws.views.map((v) => ({ ...v })) : undefined,
      pageSetup: ws.pageSetup ? { ...ws.pageSetup } : undefined,
    });
    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const target = copyWs.getRow(rowNumber);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const dest = target.getCell(colNumber);
        dest.value = cell.value;
        if (cell.numFmt) dest.numFmt = cell.numFmt;
        if (cell.font) dest.font = { ...cell.font };
      });
      target.commit();
    });
    if (ws.autoFilter) copyWs.autoFilter = ws.autoFilter;
  } else if (action.kind === "dataValidationList") {
    const startRow = (action.hasHeader ?? true) ? 2 : 1;
    const endRow = Math.max(50, ws.rowCount + 20);
    const colLetter = colIndexToLetter(action.colIndex);
    const formulaList = `"${action.options.map((o) => o.replace(/"/g, "")).join(",")}"`;
    for (let r = startRow; r <= endRow; r++) {
      ws.getCell(`${colLetter}${r}`).dataValidation = {
        type: "list",
        allowBlank: true,
        formulae: [formulaList],
        showErrorMessage: true,
        errorTitle: "입력 제한",
        error: `허용 목록(${action.options.join(", ")})에서 선택해 주세요.`,
      };
    }
  } else if (action.kind === "printTitleRows") {
    ws.pageSetup = {
      ...ws.pageSetup,
      printTitlesRow: action.rows ?? undefined,
    };
  } else if (action.kind === "sheetProtection") {
    if (action.protected) {
      await ws.protect("", {
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        insertRows: false,
        deleteRows: false,
      });
    } else {
      ws.unprotect();
    }
  } else if (action.kind === "trimWhitespace") {
    ws.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        if (typeof cell.value === "string") {
          const cleaned = cell.value.trim().replace(/\s{2,}/g, " ");
          if (cleaned !== cell.value) cell.value = cleaned;
        }
      });
      row.commit();
    });
  } else if (action.kind === "removeEmptyRows") {
    const emptyRows: number[] = [];
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      let hasValue = false;
      row.eachCell({ includeEmpty: false }, (cell) => {
        if (cell.value !== null && cell.value !== undefined && String(cell.value).trim() !== "") {
          hasValue = true;
        }
      });
      if (!hasValue) emptyRows.push(r);
    }
    for (let i = emptyRows.length - 1; i >= 0; i--) {
      ws.spliceRows(emptyRows[i], 1);
    }
  } else if (action.kind === "appendSummaryRow") {
    const lastDataRow = ws.rowCount;
    const colCount = Math.max(1, ws.columnCount);
    if (lastDataRow >= 2) {
      const summaryValues: unknown[] = [];
      for (let c = 1; c <= colCount; c++) {
        if (c === 1) {
          summaryValues.push("합계");
          continue;
        }
        let numericCount = 0;
        let sum = 0;
        for (let r = 2; r <= lastDataRow; r++) {
          const val = comparableCellValue(ws.getRow(r).getCell(c).value);
          if (typeof val === "number" && Number.isFinite(val)) {
            numericCount++;
            sum += val;
          }
        }
        if (numericCount > 0) {
          const colLetter = colIndexToLetter(c);
          summaryValues.push({ formula: `SUM(${colLetter}2:${colLetter}${lastDataRow})`, result: sum });
        } else {
          summaryValues.push("");
        }
      }
      const added = ws.addRow(summaryValues);
      added.font = { name: "KimjungchulGothic", size: 11, bold: true };
      for (let c = 2; c <= colCount; c++) {
        const cell = added.getCell(c);
        if (typeof cell.value === "object" && cell.value !== null) {
          cell.numFmt = "#,##0";
        }
      }
    }
  } else if (action.kind === "autoFitColumns") {
    const colCount = Math.max(1, ws.columnCount);
    for (let c = 1; c <= colCount; c++) {
      let maxWidth = 10;
      ws.eachRow({ includeEmpty: false }, (row) => {
        const text = String(comparableCellValue(row.getCell(c).value) ?? "");
        // 한글(전각)은 영문 대비 1.8배 폭으로 계산
        let width = 0;
        for (const ch of text) {
          width += /[\u1100-\u11FF\u3130-\u318F\uAC00-\uD7A3]/.test(ch) ? 1.8 : 1;
        }
        if (width + 4 > maxWidth) maxWidth = width + 4;
      });
      ws.getColumn(c).width = Math.min(48, Math.ceil(maxWidth));
    }
  } else if (action.kind === "unhideAllRowsAndColumns") {
    ws.eachRow({ includeEmpty: true }, (row) => {
      if (row.hidden) row.hidden = false;
    });
    for (let c = 1; c <= ws.columnCount; c++) {
      const col = ws.getColumn(c);
      if (col.hidden) col.hidden = false;
    }
  } else if (action.kind === "sheetTabColor") {
    if (action.argb) {
      ws.properties.tabColor = { argb: action.argb };
    } else {
      delete (ws.properties as { tabColor?: unknown }).tabColor;
    }
  } else if (action.kind === "createGroupSummarySheet") {
    const groupCol = action.groupCol ?? 1;
    let valueCol = action.valueCol ?? 2;
    if (action.valueCol === undefined) {
      for (let c = 2; c <= Math.max(2, ws.columnCount); c++) {
        if (typeof comparableCellValue(ws.getRow(2).getCell(c).value) === "number") {
          valueCol = c;
          break;
        }
      }
    }
    const lastDataRow = Math.max(2, ws.rowCount);
    const groups = new Map<string, { count: number; sum: number }>();
    for (let r = 2; r <= lastDataRow; r++) {
      const key = String(comparableCellValue(ws.getRow(r).getCell(groupCol).value) || "").trim();
      if (!key || key === "합계" || key.toLowerCase() === "total") continue;
      const rawVal = comparableCellValue(ws.getRow(r).getCell(valueCol).value);
      const num = typeof rawVal === "number" ? rawVal : Number(rawVal);
      const cur = groups.get(key) ?? { count: 0, sum: 0 };
      cur.count += 1;
      if (Number.isFinite(num)) cur.sum += num;
      groups.set(key, cur);
    }

    let summaryName = "그룹별_요약";
    let idx = 2;
    while (wb.getWorksheet(summaryName)) summaryName = `그룹별_요약_${idx++}`;
    const summaryWs = wb.addWorksheet(summaryName, {
      views: [{ state: "frozen", ySplit: 1 }],
      properties: { tabColor: { argb: "FF1B3C73" } },
    });

    const srcName = `'${ws.name.replace(/'/g, "''")}'`;
    const gColLetter = colIndexToLetter(groupCol);
    const vColLetter = colIndexToLetter(valueCol);
    const gRange = `${srcName}!$${gColLetter}$2:$${gColLetter}$${lastDataRow}`;
    const vRange = `${srcName}!$${vColLetter}$2:$${vColLetter}$${lastDataRow}`;

    const hdr = summaryWs.addRow(["구분", "건수", "합계", "평균"]);
    hdr.font = { name: "KimjungchulGothic", size: 11, bold: true };

    let rowNum = 2;
    let totalCount = 0;
    let totalSum = 0;
    for (const [label, agg] of groups.entries()) {
      const r = summaryWs.addRow([
        label,
        { formula: `COUNTIF(${gRange},A${rowNum})`, result: agg.count },
        { formula: `SUMIF(${gRange},A${rowNum},${vRange})`, result: agg.sum },
        { formula: `AVERAGEIF(${gRange},A${rowNum},${vRange})`, result: agg.count > 0 ? agg.sum / agg.count : 0 },
      ]);
      r.font = { name: "KimjungchulGothic", size: 11 };
      r.getCell(2).numFmt = "#,##0";
      r.getCell(3).numFmt = "#,##0";
      r.getCell(4).numFmt = "#,##0";
      totalCount += agg.count;
      totalSum += agg.sum;
      rowNum++;
    }

    if (rowNum > 2) {
      const tot = summaryWs.addRow([
        "총합계",
        { formula: `SUM(B2:B${rowNum - 1})`, result: totalCount },
        { formula: `SUM(C2:C${rowNum - 1})`, result: totalSum },
        { formula: `AVERAGE(D2:D${rowNum - 1})`, result: totalCount > 0 ? totalSum / groups.size : 0 },
      ]);
      tot.font = { name: "KimjungchulGothic", size: 11, bold: true };
      tot.getCell(2).numFmt = "#,##0";
      tot.getCell(3).numFmt = "#,##0";
      tot.getCell(4).numFmt = "#,##0";
    }
    summaryWs.columns = [{ width: 20 }, { width: 12 }, { width: 18 }, { width: 18 }];
  } else if (action.kind === "defineNamedRange") {
    const safeName = action.name.replace(/[^0-9A-Za-z가-힣_]/g, "_") || "데이터범위";
    const lastCol = colIndexToLetter(Math.max(1, ws.columnCount || 5));
    const lastRow = Math.max(2, ws.rowCount || 2);
    const ref = action.range ?? `'${ws.name.replace(/'/g, "''")}'!$A$1:$${lastCol}$${lastRow}`;
    wb.definedNames.add(ref, safeName);
  } else if (action.kind === "setCellNote") {
    const cell = ws.getCell(action.cellRef);
    if (action.note && action.note.trim().length > 0) {
      cell.note = action.note;
    } else {
      delete (cell as { note?: unknown }).note;
    }
  } else if (action.kind === "appendStatusFormulaColumn") {
    const valueCol = Math.max(1, action.valueCol ?? 2);
    const threshold = action.threshold ?? 100000;
    const statusCol = Math.max(valueCol + 1, (ws.columnCount || valueCol) + 1);
    const valLetter = colIndexToLetter(valueCol);
    const headerCell = ws.getRow(1).getCell(statusCol);
    headerCell.value = action.headerTitle ?? "판정";
    headerCell.font = { name: "KimjungchulGothic", size: 11, bold: true };
    const lastRow = Math.max(2, ws.rowCount || 2);
    for (let r = 2; r <= lastRow; r++) {
      const raw = comparableCellValue(ws.getRow(r).getCell(valueCol).value);
      const num = typeof raw === "number" ? raw : Number(String(raw).replace(/,/g, ""));
      const isOver = Number.isFinite(num) && num >= threshold;
      const result = Number.isFinite(num) ? (isOver ? "기준초과" : "정상") : "확인";
      const cell = ws.getRow(r).getCell(statusCol);
      cell.value = {
        formula: `IFERROR(IF(AND(ISNUMBER(${valLetter}${r}),${valLetter}${r}>=${threshold}),"기준초과","정상"),"확인")`,
        result,
      };
      cell.font = { name: "KimjungchulGothic", size: 11 };
    }
  } else if (action.kind === "appendLookupFormulaRow") {
    const keyCol = Math.max(1, action.keyCol ?? 1);
    const valueCol = Math.max(keyCol + 1, action.valueCol ?? 2);
    const lastDataRow = Math.max(2, ws.rowCount || 2);
    const keyLetter = colIndexToLetter(keyCol);
    const valLetter = colIndexToLetter(valueCol);
    const firstKeyRaw = String(comparableCellValue(ws.getRow(2).getCell(keyCol).value) || "항목");
    const targetKey = action.lookupKey ?? firstKeyRaw;
    let matchedVal: number | string = 0;
    for (let r = 2; r <= lastDataRow; r++) {
      const k = String(comparableCellValue(ws.getRow(r).getCell(keyCol).value));
      if (k === targetKey) {
        matchedVal = comparableCellValue(ws.getRow(r).getCell(valueCol).value);
        break;
      }
    }
    const escapedKey = targetKey.replace(/"/g, '""');
    const colOffset = valueCol - keyCol + 1;
    const lookupRow = ws.addRow([
      `조회(${targetKey})`,
      {
        formula: `IFERROR(VLOOKUP("${escapedKey}",${keyLetter}2:${valLetter}${lastDataRow},${colOffset},FALSE),0)`,
        result: matchedVal,
      },
      {
        formula: `IFERROR(INDEX(${valLetter}2:${valLetter}${lastDataRow},MATCH("${escapedKey}",${keyLetter}2:${keyLetter}${lastDataRow},0)),0)`,
        result: matchedVal,
      },
    ]);
    lookupRow.font = { name: "KimjungchulGothic", size: 11, bold: true };
  } else if (action.kind === "appendStatsSummaryBlock") {
    const valueCol = Math.max(1, action.valueCol ?? 2);
    const valLetter = colIndexToLetter(valueCol);
    const lastDataRow = Math.max(2, ws.rowCount || 2);
    const nums: number[] = [];
    for (let r = 2; r <= lastDataRow; r++) {
      const raw = comparableCellValue(ws.getRow(r).getCell(valueCol).value);
      const n = typeof raw === "number" ? raw : Number(String(raw).replace(/,/g, ""));
      if (Number.isFinite(n) && String(raw).trim() !== "") nums.push(n);
    }
    const sorted = [...nums].sort((a, b) => a - b);
    const sum = nums.reduce((a, b) => a + b, 0);
    const avg = nums.length > 0 ? Math.round((sum / nums.length) * 10) / 10 : 0;
    const median =
      sorted.length === 0
        ? 0
        : sorted.length % 2 === 1
          ? sorted[Math.floor(sorted.length / 2)]
          : (sorted[sorted.length / 2 - 1] + sorted[sorted.length / 2]) / 2;
    const min = sorted.length > 0 ? sorted[0] : 0;
    const max = sorted.length > 0 ? sorted[sorted.length - 1] : 0;
    const range = `${valLetter}2:${valLetter}${lastDataRow}`;

    const statDefs: Array<[string, string, number]> = [
      ["통계-합계", `SUM(${range})`, sum],
      ["통계-평균(소수1)", `ROUND(AVERAGE(${range}),1)`, avg],
      ["통계-중앙값", `MEDIAN(${range})`, median],
      ["통계-최솟값", `MIN(${range})`, min],
      ["통계-최댓값", `MAX(${range})`, max],
    ];
    for (const [label, formula, result] of statDefs) {
      const row = ws.addRow([label, { formula, result }]);
      row.font = { name: "KimjungchulGothic", size: 11, bold: true };
      row.getCell(2).numFmt = "#,##0.##";
    }
  } else if (action.kind === "appendTextNormalizedColumn") {
    const sourceCol = Math.max(1, action.sourceCol ?? 1);
    const targetCol = Math.max(sourceCol + 1, (ws.columnCount || sourceCol) + 1);
    const srcLetter = colIndexToLetter(sourceCol);
    const hdr = ws.getRow(1).getCell(targetCol);
    hdr.value = action.headerTitle ?? "정규화코드";
    hdr.font = { name: "KimjungchulGothic", size: 11, bold: true };
    const lastRow = Math.max(2, ws.rowCount || 2);
    for (let r = 2; r <= lastRow; r++) {
      const raw = String(comparableCellValue(ws.getRow(r).getCell(sourceCol).value)).trim();
      const normalized = `${raw.slice(0, 4)}-${raw.length}`;
      const cell = ws.getRow(r).getCell(targetCol);
      cell.value = {
        formula: `IF(ISBLANK(${srcLetter}${r}),"",LEFT(TRIM(${srcLetter}${r}),4)&"-"&LEN(TRIM(${srcLetter}${r})))`,
        result: raw.length === 0 ? "" : normalized,
      };
      cell.font = { name: "KimjungchulGothic", size: 11 };
    }
  } else if (action.kind === "appendDateAuditRow") {
    const iso = action.dateIso ?? new Date().toISOString().slice(0, 10);
    const [yStr, mStr, dStr] = iso.split("-");
    const y = Number(yStr) || 2026;
    const m = Number(mStr) || 12;
    const d = Number(dStr) || 27;
    const nextRowIdx = (ws.rowCount || 1) + 1;
    const row = ws.addRow([
      "작성기준일",
      { formula: `DATE(${y},${m},${d})`, result: new Date(Date.UTC(y, m - 1, d)) },
      { formula: `YEAR(B${nextRowIdx})`, result: y },
      { formula: `MONTH(B${nextRowIdx})`, result: m },
    ]);
    row.font = { name: "KimjungchulGothic", size: 11, bold: true };
    row.getCell(2).numFmt = "yyyy-mm-dd";
  } else if (action.kind === "appendJoinedTagColumn") {
    const colA = Math.max(1, action.colA ?? 1);
    const colB = Math.max(1, action.colB ?? 2);
    const delim = action.delimiter ?? " · ";
    const targetCol = Math.max(colA, colB, ws.columnCount || 2) + 1;
    const aLetter = colIndexToLetter(colA);
    const bLetter = colIndexToLetter(colB);
    const hdr = ws.getRow(1).getCell(targetCol);
    hdr.value = "통합라벨";
    hdr.font = { name: "KimjungchulGothic", size: 11, bold: true };
    const lastRow = Math.max(2, ws.rowCount || 2);
    const escapedDelim = delim.replace(/"/g, '""');
    for (let r = 2; r <= lastRow; r++) {
      const aVal = String(comparableCellValue(ws.getRow(r).getCell(colA).value)).trim();
      const bVal = String(comparableCellValue(ws.getRow(r).getCell(colB).value)).trim();
      const joined = [aVal, bVal].filter(Boolean).join(delim).replace(/\s{2,}/g, " ");
      const cell = ws.getRow(r).getCell(targetCol);
      cell.value = {
        formula: `SUBSTITUTE(TEXTJOIN("${escapedDelim}",TRUE,${aLetter}${r},${bLetter}${r}),"  "," ")`,
        result: joined,
      };
      cell.font = { name: "KimjungchulGothic", size: 11 };
    }
  } else if (action.kind === "appendWorkdayScheduleRow") {
    const startIso = action.startIso ?? "2026-12-01";
    const endIso = action.endIso ?? "2026-12-31";
    const [sy, sm, sd] = startIso.split("-").map(Number);
    const [ey, em, ed] = endIso.split("-").map(Number);
    const startDt = new Date(Date.UTC(sy, sm - 1, sd));
    const endDt = new Date(Date.UTC(ey, em - 1, ed));
    let workdays = 0;
    for (let t = startDt.getTime(); t <= endDt.getTime(); t += 86400000) {
      const dow = new Date(t).getUTCDay();
      if (dow !== 0 && dow !== 6) workdays++;
    }
    const nextMonth = new Date(Date.UTC(sy, sm, sd));
    const nextRowIdx = (ws.rowCount || 1) + 1;
    const row = ws.addRow([
      "근무일정",
      { formula: `DATE(${sy},${sm},${sd})`, result: startDt },
      { formula: `NETWORKDAYS(DATE(${sy},${sm},${sd}),DATE(${ey},${em},${ed}))`, result: workdays },
      { formula: `EDATE(B${nextRowIdx},1)`, result: nextMonth },
    ]);
    row.font = { name: "KimjungchulGothic", size: 11, bold: true };
    row.getCell(2).numFmt = "yyyy-mm-dd";
    row.getCell(4).numFmt = "yyyy-mm-dd";
  } else if (action.kind === "appendLoanPmtSummary") {
    const principal = Math.max(1, action.principal ?? 10000000);
    const annualRate = Math.max(0, action.annualRate ?? 0.048);
    const months = Math.max(1, action.months ?? 12);
    const r = annualRate / 12;
    const monthlyPmt =
      r === 0
        ? Math.round(principal / months)
        : Math.round((principal * r * Math.pow(1 + r, months)) / (Math.pow(1 + r, months) - 1));
    const row = ws.addRow([
      "월상환액(PMT)",
      {
        formula: `ROUND(PMT(${annualRate}/12,${months},-${principal}),0)`,
        result: monthlyPmt,
      },
    ]);
    row.font = { name: "KimjungchulGothic", size: 11, bold: true };
    row.getCell(2).numFmt = "#,##0";
  } else if (action.kind === "applyReportTableStyle") {
    const colCount = Math.max(1, ws.columnCount || 4);
    const rowCount = Math.max(1, ws.rowCount || 1);
    const thinBorder = {
      top: { style: "thin" as const, color: { argb: "FFCBD5E1" } },
      bottom: { style: "thin" as const, color: { argb: "FFCBD5E1" } },
      left: { style: "thin" as const, color: { argb: "FFCBD5E1" } },
      right: { style: "thin" as const, color: { argb: "FFCBD5E1" } },
    };
    const headerRow = ws.getRow(1);
    headerRow.height = 24;
    for (let c = 1; c <= colCount; c++) {
      const cell = headerRow.getCell(c);
      cell.font = { name: "KimjungchulGothic", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1B3C73" } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = thinBorder;
    }
    for (let r = 2; r <= rowCount; r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= colCount; c++) {
        const cell = row.getCell(c);
        const val = comparableCellValue(cell.value);
        const isNum = typeof val === "number";
        cell.font = { name: "KimjungchulGothic", size: 10.5 };
        cell.alignment = { horizontal: isNum ? "right" : "left", vertical: "middle", wrapText: true };
        cell.border = thinBorder;
        if (isNum && !cell.numFmt) {
          cell.numFmt = "#,##0";
        }
      }
    }
  } else if (action.kind === "groupDetailRows") {
    const startRow = Math.max(2, action.startRow ?? 2);
    const endRow = Math.max(startRow, action.endRow ?? Math.max(startRow, (ws.rowCount || startRow) - 1));
    for (let r = startRow; r <= endRow; r++) {
      ws.getRow(r).outlineLevel = 1;
    }
  } else if (action.kind === "appendVarianceCheckColumn") {
    const budgetCol = Math.max(1, action.budgetCol ?? 2);
    const actualCol = Math.max(1, action.actualCol ?? 3);
    const targetCol = Math.max(budgetCol, actualCol, ws.columnCount || 3) + 1;
    const bLetter = colIndexToLetter(budgetCol);
    const aLetter = colIndexToLetter(actualCol);
    const hdr = ws.getRow(1).getCell(targetCol);
    hdr.value = "편차(절댓값)";
    hdr.font = { name: "KimjungchulGothic", size: 11, bold: true };
    const lastRow = Math.max(2, ws.rowCount || 2);
    for (let r = 2; r <= lastRow; r++) {
      const bVal = Number(comparableCellValue(ws.getRow(r).getCell(budgetCol).value)) || 0;
      const aVal = Number(comparableCellValue(ws.getRow(r).getCell(actualCol).value)) || 0;
      const diffAbs = Math.abs(aVal - bVal);
      const cell = ws.getRow(r).getCell(targetCol);
      cell.value = {
        formula: `ABS(${aLetter}${r}-${bLetter}${r})`,
        result: diffAbs,
      };
      cell.font = { name: "KimjungchulGothic", size: 11 };
      cell.numFmt = "#,##0";
    }
  } else if (action.kind === "fillDownColumn") {
    const colIndex = Math.max(1, action.colIndex ?? 2);
    const seedVal = ws.getRow(2).getCell(colIndex).value;
    const lastRow = Math.max(2, ws.rowCount || 2);
    for (let r = 3; r <= lastRow; r++) {
      const target = ws.getRow(r).getCell(colIndex);
      if (target.value === null || target.value === undefined || String(target.value).trim() === "") {
        target.value = seedVal;
      }
    }
  } else if (action.kind === "appendUniqueListColumn") {
    const sourceCol = Math.max(1, action.sourceCol ?? 1);
    const targetCol = Math.max(sourceCol + 1, (ws.columnCount || sourceCol) + 1);
    const srcLetter = colIndexToLetter(sourceCol);
    const lastRow = Math.max(2, ws.rowCount || 2);
    const seen = new Set<string>();
    const uniques: string[] = [];
    for (let r = 2; r <= lastRow; r++) {
      const v = String(comparableCellValue(ws.getRow(r).getCell(sourceCol).value)).trim();
      if (v && !seen.has(v)) {
        seen.add(v);
        uniques.push(v);
      }
    }
    const hdr = ws.getRow(1).getCell(targetCol);
    hdr.value = "고유목록";
    hdr.font = { name: "KimjungchulGothic", size: 11, bold: true };
    if (uniques.length > 0) {
      const firstCell = ws.getRow(2).getCell(targetCol);
      firstCell.value = {
        formula: `_xlfn.UNIQUE(${srcLetter}2:${srcLetter}${lastRow})`,
        result: uniques[0],
      };
      firstCell.font = { name: "KimjungchulGothic", size: 11 };
      for (let i = 1; i < uniques.length; i++) {
        const spillCell = ws.getRow(2 + i).getCell(targetCol);
        spillCell.value = uniques[i];
        spillCell.font = { name: "KimjungchulGothic", size: 11 };
      }
    }
  } else if (action.kind === "pageSetup") {
    ws.pageSetup = {
      ...ws.pageSetup,
      orientation: action.orientation,
      fitToPage: action.fitToWidth === 1,
      fitToWidth: action.fitToWidth,
      fitToHeight: 0,
    };
  }

  const out = await wb.xlsx.writeBuffer();
  return new Uint8Array(out);
}

/**
 * RFC 4180 호환 CSV/TSV 파서 (XLSX-371 / XLSX-372).
 * delimiter를 생략하면 첫 줄에 탭(\t)이 쉼표(,)보다 많을 때 자동으로 TSV로 파싱한다.
 */
export function parseCsvRows(csvText: string, delimiter?: "," | "\t"): string[][] {
  const text = csvText.replace(/^\uFEFF/, "");
  const firstLine = text.split(/\r?\n/, 1)[0] ?? "";
  const sep =
    delimiter ??
    ((firstLine.match(/\t/g)?.length ?? 0) > (firstLine.match(/,/g)?.length ?? 0) ? "\t" : ",");
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === sep) {
      row.push(field);
      field = "";
    } else if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function escapeCsvField(value: unknown): string {
  const str = comparableCellValue(value);
  const text = String(str);
  if (/[",\r\n]/.test(text)) {
    return `"${text.replace(/"/g, '""')}"`;
  }
  return text;
}

/**
 * XLSX 워크북의 지정 시트를 UTF-8 BOM 포함 CSV 문자열로 내보낸다 (XLSX-378).
 */
export async function exportXlsxSheetToCsv(bytes: Uint8Array, sheetIndex = 0): Promise<string> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const input = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  await wb.xlsx.load(input as ArrayBuffer);
  const ws = wb.worksheets[sheetIndex] ?? wb.worksheets[0];
  if (!ws) return "\uFEFF";

  const lines: string[] = [];
  const colCount = Math.max(1, ws.columnCount);
  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const cells: string[] = [];
    for (let c = 1; c <= colCount; c++) {
      cells.push(escapeCsvField(row.getCell(c).value));
    }
    lines.push(cells.join(","));
  }
  return "\uFEFF" + lines.join("\r\n");
}

/**
 * CSV 텍스트를 신규 시트로 추가하거나 새 XLSX 워크북으로 변환한다 (XLSX-371).
 */
export async function importCsvIntoXlsx(
  existingBytes: Uint8Array | null,
  csvText: string,
  sheetName = "CSV_가져오기",
): Promise<Uint8Array> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  if (existingBytes && existingBytes.byteLength > 0) {
    const input = existingBytes.buffer.slice(existingBytes.byteOffset, existingBytes.byteOffset + existingBytes.byteLength);
    await wb.xlsx.load(input as ArrayBuffer);
  }

  let safeName = sheetName.replace(/[:\\/?*[\]]/g, "_").slice(0, 28) || "CSV";
  let suffix = 1;
  while (wb.getWorksheet(safeName)) {
    safeName = `${sheetName.slice(0, 24)}_${suffix++}`;
  }

  const ws = wb.addWorksheet(safeName, {
    views: [{ state: "frozen", ySplit: 1 }],
  });
  const rows = parseCsvRows(csvText);
  for (let i = 0; i < rows.length; i++) {
    const parsed = rows[i].map((cell) => {
      const trimmed = cell.trim();
      if (trimmed !== "" && /^-?\d+(?:\.\d+)?$/.test(trimmed)) return Number(trimmed);
      return cell;
    });
    const added = ws.addRow(parsed);
    added.font = { name: "KimjungchulGothic", size: 11, bold: i === 0 };
  }
  const out = await wb.xlsx.writeBuffer();
  return new Uint8Array(out);
}

export interface XlsxChartDataPoint {
  label: string;
  value: number;
}

export interface XlsxChartPreviewData {
  seriesName: string;
  points: XlsxChartDataPoint[];
}

/**
 * 활성 워크시트에서 첫 텍스트 열(범주)과 첫 숫자 열(값)을 추출해
 * 막대/원형 차트 미리보기 데이터셋을 구성한다 (XLSX-291/294).
 */
export async function extractXlsxChartData(
  bytes: Uint8Array,
  sheetIndex = 0,
): Promise<XlsxChartPreviewData> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const input = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  await wb.xlsx.load(input as ArrayBuffer);
  const ws = wb.worksheets[sheetIndex] ?? wb.worksheets[0];
  if (!ws || ws.rowCount < 2) return { seriesName: "값", points: [] };

  const colCount = Math.max(2, ws.columnCount);
  let valueCol = 2;
  for (let c = 2; c <= colCount; c++) {
    const v = comparableCellValue(ws.getRow(2).getCell(c).value);
    if (typeof v === "number") {
      valueCol = c;
      break;
    }
  }

  const seriesName = String(comparableCellValue(ws.getRow(1).getCell(valueCol).value) || "값");
  const points: XlsxChartDataPoint[] = [];
  for (let r = 2; r <= Math.min(ws.rowCount, 30); r++) {
    const label = String(comparableCellValue(ws.getRow(r).getCell(1).value) || "").trim();
    if (!label || label === "합계" || label.toLowerCase() === "total") continue;
    const rawVal = comparableCellValue(ws.getRow(r).getCell(valueCol).value);
    const num = typeof rawVal === "number" ? rawVal : Number(rawVal);
    if (Number.isFinite(num)) {
      points.push({ label, value: num });
    }
  }
  return { seriesName, points };
}

export interface XlsxChartTrendStats {
  total: number;
  average: number;
  topLabel: string | null;
  topSharePercent: number;
}

/**
 * 추출된 차트 데이터셋에서 합계·평균·최대 항목·점유율(%)을 계산한다 (XLSX-301).
 */
export function computeChartTrendStats(chart: XlsxChartPreviewData): XlsxChartTrendStats {
  if (chart.points.length === 0) {
    return { total: 0, average: 0, topLabel: null, topSharePercent: 0 };
  }
  const total = chart.points.reduce((acc, p) => acc + p.value, 0);
  const average = Math.round((total / chart.points.length) * 10) / 10;
  let top = chart.points[0];
  for (const p of chart.points) {
    if (p.value > top.value) top = p;
  }
  const topSharePercent = total > 0 ? Math.round((top.value / total) * 1000) / 10 : 0;
  return { total, average, topLabel: top.label, topSharePercent };
}
