import {normalizeXlsxFormulaCaches} from "../adapters/office/xlsxFormulaCaches.js";
import {XlsxFunctionGallery} from "./XlsxFunctionGallery";
import {insertMath,readDestination,type Destination} from "../adapters/office/xlsxIntegerFunctions";
import { useEngineLifecycle } from "./useEngineLifecycle";
import { downloadName } from "../adapters/office/inputSafety.js";
import { useOfficeFile } from "./useOfficeFile";
import ko from "@betteroffice/xlsx-i18n/ko";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { defineXlsxPlugin, type XlsxPluginSelection, EditorToolbar, XlsxEditor, type XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";
import { BarChart3, BookOpen, Copy, Check, Loader2, SlidersHorizontal } from "lucide-react";
import { useOfficeStorage } from "../adapters/office/storage";
import {
  computeChartTrendStats,
  exportXlsxSheetToCsv,
  extractXlsxChartData,
  importCsvIntoXlsx,
  transformXlsxWorkbook,
  type XlsxChartPreviewData,
  type XlsxTransformAction,
} from "../adapters/office/xlsxTransform";
import {
  createBetterOfficeCommandAdapter,
  type ChurchOfficeCommandAdapter,
} from "../adapters/office/commandAdapter";
import { OfficeRibbon, OfficeStatusBar } from "./OfficeRibbon";
import { BiblicalLanguagePopover } from "./BiblicalLanguagePopover";
import type { OfficeDocumentItem } from "../types/office";

export interface SpreadsheetPanelProps {
  document: OfficeDocumentItem;
  canEdit: boolean;
  fullScreen?: boolean;
  onUpdated: (updated: OfficeDocumentItem) => void;
  onSubmitApproval?: () => void;
  onCreateNew?: () => void;
  onRename?: () => void;
  onDelete?: () => void;
  onClose: () => void;
}

const FORMULA_HELPERS = [
  { category: "집계", name: "SUM", syntax: "=SUM(C2:C20)", desc: "선택 범위의 합계" },
  { category: "집계", name: "AVERAGE", syntax: "=AVERAGE(C2:C20)", desc: "선택 범위의 평균" },
  { category: "집계", name: "COUNT", syntax: "=COUNT(C2:C20)", desc: "숫자 셀 개수" },
  { category: "조건", name: "IF", syntax: '=IF(C2>=D2, "적정", "초과")', desc: "조건에 따라 값 분기" },
  { category: "조건", name: "IFERROR", syntax: "=IFERROR(D2/C2, 0)", desc: "오류 시 대체값 반환" },
  { category: "조건", name: "SUMIF", syntax: '=SUMIF(B2:B20, "청년부", C2:C20)', desc: "조건 일치 항목 합계" },
  { category: "조건", name: "COUNTIF", syntax: '=COUNTIF(B2:B20, "청년부")', desc: "조건 일치 셀 개수" },
  { category: "조회", name: "VLOOKUP", syntax: "=VLOOKUP(A2, Sheet2!A:C, 3, FALSE)", desc: "세로 표에서 값 검색" },
  { category: "조회", name: "XLOOKUP", syntax: '=XLOOKUP(A2, Sheet2!A:A, Sheet2!C:C, "없음")', desc: "유연한 키-값 검색" },
  { category: "날짜", name: "TODAY", syntax: "=TODAY()", desc: "오늘 날짜 자동 입력" },
  { category: "서식", name: "TEXT", syntax: '=TEXT(C2, "#,##0원")', desc: "숫자·날짜를 서식 텍스트로 변환" },
] as const;

/**
 * BetterOffice Rust/WASM XLSX 공식 React 에디터 (@betteroffice/xlsx-react@0.6.1, Apache-2.0).
 * 빈 신규 통합 문서는 ExcelJS(MIT)로 유효한 초기 XLSX를 자동 생성해 즉시 편집한다.
 */
export default function SpreadsheetPanel({
  document: doc,
  canEdit,
  fullScreen = false,
  onUpdated,
  onSubmitApproval,
  onCreateNew,
  onRename,
  onDelete,
  onClose,
}: SpreadsheetPanelProps) {
  const editorApiRef = useRef<XlsxAsyncEditorApi | null>(null);
  const workspaceApi = useOfficeStorage();
  const [commands, setCommands] = useState<ChurchOfficeCommandAdapter | null>(null);

  const [fileBytes, setFileBytes] = useState<Uint8Array | null>(null);
  const [sheetNonce, setSheetNonce] = useState(0);
  const [loading, setLoading] = useState(true);
  const selection=useRef<XlsxPluginSelection>(null);
  const selectionPlugins=useMemo(()=>[defineXlsxPlugin({
    id:"hanabok-formulas",
    createState:()=>({}),
    initialize:({snapshot})=>{selection.current=snapshot.selection;},
    onEvent:({snapshot})=>{selection.current=snapshot.selection;},
  })],[]);
  const [gallery,setGallery]=useState<{api:XlsxAsyncEditorApi;dest:Destination}|null>(null);
  useEffect(()=>setGallery(null),[fileBytes,canEdit]);
  const [formulaOpen, setFormulaOpen] = useState(false);
  const [dataToolsOpen, setDataToolsOpen] = useState(false);
  const [chartOpen, setChartOpen] = useState(false);
  const [chartType, setChartType] = useState<"bar" | "pie">("bar");
  const [chartData, setChartData] = useState<XlsxChartPreviewData | null>(null);
  const [sortColIndex, setSortColIndex] = useState(1);
  const [transforming, setTransforming] = useState(false);
  const csvInputRef = useRef<HTMLInputElement | null>(null);
  const [copiedFormula, setCopiedFormula] = useState<string | null>(null);

  const serialize = useCallback(async () => editorApiRef.current?.save(), []);
  const {
    message,
    setMessage,
    failed,
    setFailed,
    saving, dirty,
    markDirty,
    autoSaveEnabled,
    setAutoSaveEnabled,
    versions, recovery, rememberOriginal,
    properties,
    savedVersion,
    write,
    editorRoot, reportError,
  } = useOfficeFile(doc, "XLSX", canEdit, serialize, onUpdated, {
    prepareEdit: normalizeXlsxFormulaCaches,
    onPrint: () => void commands?.execute("print", null),
    onFind: () => void commands?.execute("findReplace", null),
    onReplace: () => void commands?.execute("findReplace", null),
  });
  const engine = useEngineLifecycle(fileBytes, editorApiRef, reportError, setMessage);

  const handleTransformSheet = useCallback(
    async (action: XlsxTransformAction, label: string) => {
      if (!canEdit || transforming) return;
      const api = editorApiRef.current;
      if (!api) return;
      setTransforming(true);
      setDataToolsOpen(false);
      setMessage(`${label} 적용 중...`);
      try {
        const currentBytes = await api.save();
        const nextBytes = await transformXlsxWorkbook(currentBytes, action);
        setCommands(null);
        editorApiRef.current = null;
        setFileBytes(nextBytes);
        setSheetNonce((n) => n + 1);
        markDirty();
        setMessage(`${label} 적용 완료`);
      } catch (err) {
        reportError(err);
      } finally {
        setTransforming(false);
      }
    },
    [canEdit, markDirty, reportError, setMessage, transforming],
  );

  const handleExportCsv = useCallback(async () => {
    const api = editorApiRef.current;
    if (!api) return;
    setDataToolsOpen(false);
    try {
      const currentBytes = await api.save();
      const csv = await exportXlsxSheetToCsv(currentBytes, 0);
      const url = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = downloadName(doc.title.replace(/\.xlsx$/i, ""), "csv");
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 15000);
      setMessage("CSV 내보내기 완료 (UTF-8 BOM)");
    } catch (err) {
      reportError(err);
    }
  }, [doc.title, reportError, setMessage]);

  const handleImportCsvFile = useCallback(
    async (file: File) => {
      if (!canEdit || transforming) return;
      const api = editorApiRef.current;
      if (!api) return;
      setTransforming(true);
      setDataToolsOpen(false);
      setMessage(`CSV 가져오는 중: ${file.name}...`);
      try {
        const [currentBytes, csvText] = await Promise.all([api.save(), file.text()]);
        const sheetName = file.name.replace(/\.csv$/i, "") || "CSV";
        const nextBytes = await importCsvIntoXlsx(currentBytes, csvText, sheetName);
        setCommands(null);
        editorApiRef.current = null;
        setFileBytes(nextBytes);
        setSheetNonce((n) => n + 1);
        markDirty();
        setMessage(`CSV 시트 추가 완료: ${sheetName}`);
      } catch (err) {
        reportError(err);
      } finally {
        setTransforming(false);
      }
    },
    [canEdit, markDirty, reportError, setMessage, transforming],
  );

  useEffect(() => {
    if (savedVersion.current === doc.version) return;
    savedVersion.current = null;
    const controller = new AbortController();
    const loadXlsx = async () => {
      setFailed(false);
      setFileBytes(null);
      setCommands(null);
      editorApiRef.current = null;
      setLoading(true);
      setMessage("XLSX 스프레드시트를 불러오는 중...");
      try {
        const { buffer, etag } = await workspaceApi.getDocumentBytes(doc.id);
        let bytes: Uint8Array;
        if (buffer.byteLength === 0) {
          const ExcelJS = (await import("exceljs")).default;
          const wb = new ExcelJS.Workbook();
          wb.addWorksheet("Sheet1", {
            views: [{ showGridLines: true, showRowColHeaders: true }],
            pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
          });
          const out = await wb.xlsx.writeBuffer();
          bytes = new Uint8Array(out);
        } else {
          if (controller.signal.aborted) return;
          const { validateOfficeOpen } = await import("../adapters/office/validateOfficeOpen");
          if (controller.signal.aborted) return;
          bytes = await validateOfficeOpen(buffer, "xlsx", controller.signal);
        }

        if (!controller.signal.aborted) {
          rememberOriginal(buffer, etag);
          setFileBytes(bytes);
          setMessage("편집기를 초기화하는 중...");
        }
      } catch (err) {
        if (!controller.signal.aborted) {
          reportError(err);
        }
      } finally {
        if (!controller.signal.aborted) setLoading(false);
      }
    };
    void loadXlsx();
    return () => {
      controller.abort();
    };
  }, [doc.id, doc.version]);

  return (
    <section ref={editorRoot} data-office-editor={doc.id}
      className={
        fullScreen
          ? "bg-white flex flex-col flex-1 min-h-0 h-full w-full overflow-hidden"
          : "bg-white rounded-2xl border-2 border-emerald-200 overflow-hidden shadow-sm flex flex-col h-[calc(100vh-140px)] min-h-[640px]"
      }
    >
      {gallery&&canEdit&&gallery.api===editorApiRef.current&&<XlsxFunctionGallery api={gallery.api} dest={gallery.dest} bytes={fileBytes}
        close={()=>{setGallery(null);gallery.api.focus();}}
        apply={async(entry,args,replace,phonetics)=>{
          const {api,dest}=gallery;
          if (!canEdit||saving||transforming||api!==editorApiRef.current) throw Error("편집 상태를 확인하세요.");
          const message=await insertMath(api,dest,entry,args,replace,phonetics);
          try {
            const read=await api.readCells({ranges:[dest.target]});
            if (read.ok) return message+" · "+dest.target.range.a1+" = "+read.ranges[0].cells[0][0].displayText;
          } catch { /* The formula was committed even if reading the result fails. */ }
          return message;
        }}/>}
      <OfficeRibbon
        onMathFunctions={async()=>{
          const api=editorApiRef.current;
          if (!canEdit||!api||saving||transforming) return;
          try {
            const dest=await readDestination(api,selection.current);
            if (api===editorApiRef.current) setGallery({api,dest});
          } catch(error) {reportError(error);}
        }}
        versions={versions}
        recovery={recovery}
        properties={properties}
        docTypeBadge="XLSX"
        badgeColorClass="bg-emerald-600"
        title={doc.title}
        version={doc.version}
        engineLabel="BetterOffice XLSX WASM (0.6.1)"
        canEdit={canEdit}
        saving={saving}
        loading={loading || !commands}
        statusTone={failed ? "error" : loading || saving || !commands ? "working" : "ok"}
        statusMessage={message}
        commandAdapter={commands}
        onDownload={() => void write("original")}
        onCopy={() => void write("copy")}
        onSave={() => void write("save")}
        onPrint={() => void commands?.execute("print", null)}
        onSubmitApproval={onSubmitApproval}
        onCreateNew={onCreateNew}
        onRename={onRename}
        onDelete={onDelete}
        onClose={onClose}
        unsaved={dirty}
        extraControls={
          <div className="inline-flex items-center gap-2 ml-2 relative">
            <BiblicalLanguagePopover
              disabled={!canEdit || !commands}
              onInsert={async (text) => {
                if (!commands) return false;
                try {
                  await navigator.clipboard.writeText(text);
                  return await commands.execute("pastePlainText", null);
                } catch {
                  return false;
                }
              }}
            />
            <button
              type="button"
              disabled={!commands}
              onClick={async () => {
                const next = !chartOpen;
                setChartOpen(next);
                setFormulaOpen(false);
                setDataToolsOpen(false);
                if (next) {
                  try {
                    const bytes = await editorApiRef.current?.save();
                    if (bytes) setChartData(await extractXlsxChartData(bytes));
                  } catch {
                    // ignore
                  }
                }
              }}
              className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40"
              title="현재 시트 데이터로 막대 차트 미리보기 (XLSX-291)"
            >
              <BarChart3 className="w-3.5 h-3.5" />
              차트
            </button>
            {chartOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-xl p-3 w-80 text-xs space-y-2">
                <div className="flex items-center justify-between pb-1 border-b border-slate-100">
                  <span className="font-bold text-slate-800">
                    차트 미리보기 ({chartData?.seriesName ?? "데이터"})
                  </span>
                  <div className="flex items-center gap-1.5">
                    <div className="inline-flex rounded border border-slate-200 overflow-hidden text-[10px]">
                      <button
                        type="button"
                        onClick={() => setChartType("bar")}
                        className={`px-1.5 py-0.5 ${chartType === "bar" ? "bg-[#1b3c73] text-white font-semibold" : "bg-white text-slate-600"}`}
                      >
                        막대
                      </button>
                      <button
                        type="button"
                        onClick={() => setChartType("pie")}
                        className={`px-1.5 py-0.5 ${chartType === "pie" ? "bg-[#1b3c73] text-white font-semibold" : "bg-white text-slate-600"}`}
                      >
                        원형
                      </button>
                    </div>
                    <button
                      type="button"
                      onClick={() => setChartOpen(false)}
                      className="text-slate-400 hover:text-slate-600 text-[11px]"
                    >
                      닫기
                    </button>
                  </div>
                </div>
                {chartData && chartData.points.length > 0 ? (
                  chartType === "bar" ? (
                    <div className="space-y-1.5 max-h-56 overflow-y-auto">
                      {(() => {
                        const maxVal = Math.max(1, ...chartData.points.map((p) => Math.abs(p.value)));
                        return chartData.points.map((pt, i) => (
                          <div key={`${pt.label}-${i}`} className="space-y-0.5">
                            <div className="flex justify-between text-[11px] text-slate-700">
                              <span className="truncate max-w-[140px]">{pt.label}</span>
                              <span className="font-semibold">{pt.value.toLocaleString()}</span>
                            </div>
                            <div className="h-2 rounded bg-slate-100 overflow-hidden">
                              <div
                                className={`h-full rounded ${pt.value < 0 ? "bg-rose-500" : "bg-[#1b3c73]"}`}
                                style={{ width: `${Math.min(100, (Math.abs(pt.value) / maxVal) * 100)}%` }}
                              />
                            </div>
                          </div>
                        ));
                      })()}
                    </div>
                  ) : (
                    (() => {
                      const palette = ["#1b3c73", "#44b592", "#21579a", "#ee7b80", "#6f2239", "#56533e"];
                      const positive = chartData.points.filter((p) => p.value > 0);
                      const sum = positive.reduce((a, p) => a + p.value, 0) || 1;
                      let acc = 0;
                      const slices = positive.map((p, i) => {
                        const pct = (p.value / sum) * 100;
                        const start = acc;
                        acc += pct;
                        return { ...p, pct, start, end: acc, color: palette[i % palette.length] };
                      });
                      const gradient = slices.map((s) => `${s.color} ${s.start.toFixed(1)}% ${s.end.toFixed(1)}%`).join(", ");
                      return (
                        <div className="flex items-center gap-3 py-1">
                          <div
                            className="w-24 h-24 rounded-full shrink-0 border border-slate-200"
                            style={{ background: slices.length ? `conic-gradient(${gradient})` : "#e2e8f0" }}
                            aria-label="원형 차트 미리보기"
                          />
                          <ul className="flex-1 space-y-1 max-h-36 overflow-y-auto text-[11px]">
                            {slices.map((s, i) => (
                              <li key={`${s.label}-${i}`} className="flex items-center justify-between gap-1">
                                <span className="inline-flex items-center gap-1 min-w-0">
                                  <span className="w-2 h-2 rounded-full shrink-0" style={{ backgroundColor: s.color }} />
                                  <span className="truncate">{s.label}</span>
                                </span>
                                <span className="font-semibold text-slate-700 shrink-0">{s.pct.toFixed(1)}%</span>
                              </li>
                            ))}
                          </ul>
                        </div>
                      );
                    })()
                  )
                ) : (
                  <div className="text-slate-400 py-2">
                    A열(항목명)과 B열(숫자)에 데이터를 입력하면 차트가 표시됩니다.
                  </div>
                )}
                {chartData && chartData.points.length > 0 && (() => {
                  const trend = computeChartTrendStats(chartData);
                  return (
                    <div className="pt-1.5 border-t border-slate-100 flex items-center justify-between text-[10px] text-slate-600">
                      <span>합계 {trend.total.toLocaleString()}</span>
                      <span>평균 {trend.average.toLocaleString()}</span>
                      {trend.topLabel && (
                        <span className="font-semibold text-[#1b3c73] truncate max-w-[110px]" title={trend.topLabel}>
                          최대: {trend.topLabel} ({trend.topSharePercent}%)
                        </span>
                      )}
                    </div>
                  );
                })()}
              </div>
            )}
            <button
              type="button"
              onClick={() => {
                setFormulaOpen((v) => !v);
                setDataToolsOpen(false);
                setChartOpen(false);
              }}
              className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1"
              title="실무 핵심 엑셀 함수 예제 복사"
            >
              <BookOpen className="w-3.5 h-3.5" />
              함수 도우미
            </button>
            {canEdit && (
              <button
                type="button"
                disabled={!commands || transforming}
                onClick={() => {
                  setDataToolsOpen((v) => !v);
                  setFormulaOpen(false);
                }}
                className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40"
                title="틀 고정, 자동 필터, 열 정렬, 인쇄 설정"
              >
                <SlidersHorizontal className="w-3.5 h-3.5" />
                데이터·보기
              </button>
            )}
            {dataToolsOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-xl p-3 w-72 text-xs space-y-2.5">
                <div className="flex items-center justify-between pb-1 border-b border-slate-100">
                  <span className="font-bold text-slate-800">데이터·보기·인쇄 설정</span>
                  <button
                    type="button"
                    onClick={() => setDataToolsOpen(false)}
                    className="text-slate-400 hover:text-slate-600 text-[11px]"
                  >
                    닫기
                  </button>
                </div>
                <div className="space-y-1">
                  <div className="text-[11px] font-semibold text-slate-500">틀 고정 (XLSX-341~344)</div>
                  <div className="flex flex-wrap gap-1">
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "freeze", mode: "topRow" }, "첫 행 고정")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">첫 행 고정</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "freeze", mode: "firstColumn" }, "첫 열 고정")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">첫 열 고정</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "freeze", mode: "none" }, "틀 고정 해제")} className="px-2 py-1 rounded border border-slate-200 hover:bg-slate-100">해제</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "toggleGridLines", show: true }, "눈금선 표시")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">눈금선 켜기</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "toggleGridLines", show: false }, "눈금선 숨기기")} className="px-2 py-1 rounded border border-slate-200 hover:bg-slate-100">눈금선 끄기</button>
                  </div>
                </div>
                <div className="space-y-1">
                  <div className="text-[11px] font-semibold text-slate-500">자동 필터 · 열 정렬 (XLSX-251~260)</div>
                  <div className="flex flex-wrap items-center gap-1">
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "autoFilter", enabled: true }, "자동 필터 켜기")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">필터 켜기</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "autoFilter", enabled: false }, "자동 필터 해제")} className="px-2 py-1 rounded border border-slate-200 hover:bg-slate-100">필터 해제</button>
                  </div>
                  <div className="flex items-center gap-1 pt-0.5">
                    <select
                      aria-label="정렬 기준 열"
                      value={sortColIndex}
                      onChange={(e) => setSortColIndex(Number(e.target.value))}
                      className="px-1.5 py-1 rounded border border-slate-200 bg-slate-50 text-[11px]"
                    >
                      {[1, 2, 3, 4, 5, 6].map((idx) => (
                        <option key={idx} value={idx}>
                          {String.fromCharCode(64 + idx)}열 기준
                        </option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "sortColumn", colIndex: sortColIndex, direction: "asc", hasHeader: true },
                          `${String.fromCharCode(64 + sortColIndex)}열 오름차순 정렬`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      오름차순
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "sortColumn", colIndex: sortColIndex, direction: "desc", hasHeader: true },
                          `${String.fromCharCode(64 + sortColIndex)}열 내림차순 정렬`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      내림차순
                    </button>
                  </div>
                  <div className="flex flex-wrap gap-1 pt-0.5">
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "removeDuplicates", colIndex: sortColIndex, hasHeader: true },
                          `${String.fromCharCode(64 + sortColIndex)}열 중복 행 제거`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      중복 제거
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "conditionalHighlight", rule: "negativeOrExcess" },
                          "음수·초과 조건부 서식",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-rose-50 text-rose-700"
                    >
                      음수·초과 강조
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "dataValidationList", colIndex: sortColIndex, options: ["정상", "보류", "초과", "완료"], hasHeader: true },
                          `${String.fromCharCode(64 + sortColIndex)}열 상태 드롭다운`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      상태 드롭다운
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "duplicateSheet" }, "현재 시트 복제")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      시트 복제
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "trimWhitespace" }, "셀 공백 정리")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      공백 정리
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "removeEmptyRows" }, "빈 행 제거")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      빈 행 제거
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "appendSummaryRow" }, "자동 합계(SUM) 행 추가")}
                      className="px-2 py-1 rounded border border-[#1b3c73]/30 bg-[#f0f4fa] text-[#1b3c73] font-semibold hover:bg-[#e5edf9]"
                    >
                      자동 합계 행
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendStatusFormulaColumn", valueCol: Math.max(2, sortColIndex), threshold: 100000 },
                          "IF/AND/IFERROR 상태 판정 열 추가",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      판정 열 추가
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendLookupFormulaRow", keyCol: 1, valueCol: Math.max(2, sortColIndex) },
                          "VLOOKUP / INDEX-MATCH 조회 행 추가",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      조회 수식 행
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendStatsSummaryBlock", valueCol: Math.max(2, sortColIndex) },
                          "합계·평균·중앙값·최소/최대 통계 블록 추가",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      통계 요약 블록
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendTextNormalizedColumn", sourceCol: sortColIndex },
                          `${String.fromCharCode(64 + sortColIndex)}열 텍스트 정규화 코드 추가`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      텍스트 정규화
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "appendDateAuditRow" }, "작성기준일(DATE/YEAR/MONTH) 행 추가")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      작성일 메타 행
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "applyReportTableStyle" }, "하나복 보고서 표 서식 적용")}
                      className="px-2 py-1 rounded border border-[#1b3c73]/30 bg-[#f0f4fa] text-[#1b3c73] font-semibold hover:bg-[#e5edf9]"
                    >
                      보고서 표 서식
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "groupDetailRows" }, "세부 행 그룹화(개요 수준 1)")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      행 그룹화
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "fillDownColumn", colIndex: sortColIndex },
                          `${String.fromCharCode(64 + sortColIndex)}열 아래로 채우기`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      아래로 채우기
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendUniqueListColumn", sourceCol: sortColIndex },
                          `${String.fromCharCode(64 + sortColIndex)}열 고유 목록(UNIQUE) 열 추가`,
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      고유 목록
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendVarianceCheckColumn", budgetCol: 2, actualCol: 3 },
                          "예산-실적 편차(ABS) 열 추가",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      편차(ABS) 열
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "appendJoinedTagColumn", colA: 1, colB: Math.max(2, sortColIndex) },
                          "통합 라벨(TEXTJOIN) 열 추가",
                        )
                      }
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      통합 라벨 열
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "appendWorkdayScheduleRow" }, "근무일정(NETWORKDAYS/EDATE) 행 추가")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      근무일정 행
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "appendLoanPmtSummary" }, "월상환액(PMT) 요약 행 추가")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      월상환액(PMT)
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "autoFitColumns" }, "열 너비 자동 맞춤")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      열 자동 맞춤
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "unhideAllRowsAndColumns" }, "숨긴 행·열 모두 표시")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      숨김 해제
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void handleTransformSheet(
                          { kind: "createGroupSummarySheet", groupCol: sortColIndex },
                          `${String.fromCharCode(64 + sortColIndex)}열 그룹별 요약 시트 생성`,
                        )
                      }
                      className="px-2 py-1 rounded border border-[#1b3c73]/30 bg-[#f0f4fa] text-[#1b3c73] font-semibold hover:bg-[#e5edf9]"
                    >
                      그룹 요약 시트
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "sheetTabColor", argb: "FF1B3C73" }, "네이비 시트 탭 색상")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      네이비 탭 색
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "defineNamedRange", name: "데이터범위" }, "이름 정의(데이터범위)")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50"
                    >
                      이름 정의
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleTransformSheet({ kind: "conditionalHighlight", rule: "clear" }, "조건부 서식 해제")}
                      className="px-2 py-1 rounded border border-slate-200 hover:bg-slate-100"
                    >
                      강조 해제
                    </button>
                  </div>
                </div>
                <div className="space-y-1">
                  <div className="text-[11px] font-semibold text-slate-500">인쇄 · 보호 · CSV (XLSX-353~378)</div>
                  <div className="flex flex-wrap gap-1">
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "pageSetup", orientation: "landscape", fitToWidth: 1 }, "가로 · 1페이지 폭 맞춤")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">가로 1폭 맞춤</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "pageSetup", orientation: "portrait", fitToWidth: 1 }, "세로 · 1페이지 폭 맞춤")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">세로 1폭 맞춤</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "printTitleRows", rows: "1:1" }, "1행 제목 반복 인쇄")} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">1행 반복 인쇄</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "sheetProtection", protected: true }, "시트 보호 설정")} className="px-2 py-1 rounded border border-slate-200 hover:bg-amber-50 text-amber-800">시트 보호</button>
                    <button type="button" onClick={() => void handleTransformSheet({ kind: "sheetProtection", protected: false }, "시트 보호 해제")} className="px-2 py-1 rounded border border-slate-200 hover:bg-slate-100">보호 해제</button>
                    <button type="button" onClick={() => csvInputRef.current?.click()} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">CSV/TSV 가져오기</button>
                    <button type="button" onClick={() => void handleExportCsv()} className="px-2 py-1 rounded border border-slate-200 hover:bg-emerald-50">CSV 내보내기</button>
                  </div>
                  <input
                    ref={csvInputRef}
                    type="file"
                    accept=".csv,.tsv,text/csv,text/tab-separated-values"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) void handleImportCsvFile(f);
                      e.currentTarget.value = "";
                    }}
                  />
                </div>
              </div>
            )}
            {formulaOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-xl p-3 w-80 max-h-80 overflow-y-auto text-xs space-y-1.5">
                <div className="flex items-center justify-between pb-1 border-b border-slate-100">
                  <span className="font-bold text-slate-800">실무 함수 도우미 (클릭 시 복사)</span>
                  <button
                    type="button"
                    onClick={() => setFormulaOpen(false)}
                    className="text-slate-400 hover:text-slate-600 text-[11px]"
                  >
                    닫기
                  </button>
                </div>
                {FORMULA_HELPERS.map((fn) => (
                  <button
                    key={fn.name}
                    type="button"
                    onClick={() => {
                      void navigator.clipboard?.writeText(fn.syntax).catch(() => {});
                      setCopiedFormula(fn.name);
                      setMessage(`수식 복사됨: ${fn.syntax} (셀에 Ctrl+V로 붙여넣기)`);
                      setTimeout(() => setCopiedFormula((cur) => (cur === fn.name ? null : cur)), 1800);
                    }}
                    className="w-full text-left p-2 rounded border border-slate-100 hover:border-emerald-300 hover:bg-emerald-50/40 transition-colors flex items-start justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="flex items-center gap-1.5">
                        <span className="px-1 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                          {fn.category}
                        </span>
                        <span className="font-bold text-slate-900">{fn.name}</span>
                        <span className="text-[11px] text-slate-500 truncate">{fn.desc}</span>
                      </div>
                      <code className="block text-[11px] text-emerald-800 mt-0.5 truncate">
                        {fn.syntax}
                      </code>
                    </div>
                    <span className="text-slate-400 shrink-0 mt-0.5">
                      {copiedFormula === fn.name ? (
                        <Check className="w-3.5 h-3.5 text-emerald-600" />
                      ) : (
                        <Copy className="w-3.5 h-3.5" />
                      )}
                    </span>
                  </button>
                ))}
              </div>
            )}
            {canEdit && (
              <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer">
                <input
                  type="checkbox"
                  checked={autoSaveEnabled}
                  onChange={(e) => setAutoSaveEnabled(e.target.checked)}
                  className="rounded border-slate-300"
                />
                자동 저장
              </label>
            )}
          </div>
        }
      />

      {loading || !fileBytes ? (
        <div className="flex-1 min-h-0 p-12 text-center text-sm text-slate-500 flex items-center justify-center gap-2">
          {loading && <Loader2 className="w-4 h-4 animate-spin" />}
          {message}
        </div>
      ) : (
        <div className="hanabok-office-canvas flex-1 min-h-0 w-full h-full overflow-hidden flex flex-col [&>*]:flex-1 [&>*]:min-h-0 [&>*]:w-full [&>*]:h-full">
          <XlsxEditor
            plugins={selectionPlugins}
            toolbar={<EditorToolbar.FormulaBar />}
            showSheetHeaders
            key={`${doc.id}-${sheetNonce}-${engine.attempt}`}
            className="w-full h-full"
            style={{ width: "100%", height: "100%" }}
            file={fileBytes}
            fileName={`${doc.title}.xlsx`}
            i18n={ko}
            readOnly={!canEdit}
            downloadOnSave={false}
            onDocumentChange={() => markDirty()}
            onReady={(api) => {
              if (!engine.acceptReady()) return;
              editorApiRef.current = api;
              setMessage("편집기 준비 완료");
              setCommands(createBetterOfficeCommandAdapter("betteroffice-xlsx", api.commands));
            }}
            onSave={(bytes) => void write("save", bytes)}
            onError={engine.onError}
          />
        </div>
      )}

      <OfficeStatusBar
        sync={{documentId:doc.id, version:doc.version, dirty, saving, failed}}
        storageLabel="워크스페이스"
        engineLabel="BetterOffice XLSX WASM (Apache-2.0)"
        version={doc.version}
        canEdit={canEdit}
        extraText={autoSaveEnabled ? "자동 저장 활성 · Ctrl+S 저장" : "수동 저장 · Ctrl+S 저장"}
        onZoom={(scale) => void commands?.execute("zoom", { scale })}
      />
    </section>
  );
}
