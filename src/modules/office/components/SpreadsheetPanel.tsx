import {XlsxTablePane,type TableDraft} from "./XlsxTablePane";
import {editTable,expandTableInputs,tableIndex,type TableInfo} from "../adapters/office/xlsxStructuredTable.js";
import {XlsxFilterDialog,type FilterDraft} from "./XlsxFilterDialog";
import {applyFilter,existingFilterRange,filterModes,type FilterMode} from "../adapters/office/xlsxAdvancedFilter.js";
import {XlsxSortDialog,type SortDraft} from "./XlsxSortDialog";
import {sortDetails,type SortBy} from "../adapters/office/xlsxSortDetails.js";
import {XlsxAutoFillDialog,type FillDraft} from "./XlsxAutoFillDialog";
import {autoFill,fillModes,type FillMode} from "../adapters/office/xlsxAutoFill.js";
import {XlsxPasteSpecialDialog,type PasteDraft} from "./XlsxPasteSpecialDialog";
import {pasteSpecial} from "../adapters/office/xlsxPasteSpecial.js";
import {XlsxNumberFormatDialog} from "./XlsxNumberFormatDialog";
import {XlsxAlignmentDialog,type AlignmentDraft} from "./XlsxAlignmentDialog";
import {editMerge,mergeInfo} from "../adapters/office/xlsxMerge.js";
import {XlsxBorderDialog} from "./XlsxBorderDialog";
import {XlsxCellStyleDialog,type CellStyleDraft} from "./XlsxCellStyleDialog";
import {editStyle,inspectStyle} from "../adapters/office/xlsxCellStyle.js";
import {XlsxFormulaEditor,formulaDraft,type FormulaDraft} from "./XlsxFormulaEditor";
import type {TraceTarget} from "../adapters/office/xlsxFormulaEditor.js";
import {containsArray,guardSpill,originalSpill,preserveSpills,spillDecision,spillIndex} from "../adapters/office/xlsxSpill.js";
import {runCalculation} from "../adapters/office/xlsxCalculationJob.js";
import {XlsxCalculationDialog,type CalculationDraft} from "./XlsxCalculationDialog";
import {calculationPolicy,calculateWorkbook} from "../adapters/office/xlsxCalculation.js";
import {formulaIssue,originalIntersection} from "../adapters/office/xlsxFormulaSyntax.js";
import {XlsxNamePane,type NameDraft} from "./XlsxNamePane";
import {assertNamePreserved,editName,nameIndex,selectionRef} from "../adapters/office/xlsxDefinedNames.js";
import {SheetDialog,useSheetTabs,type TabDraft} from "./XlsxSheetTabs";
import {assertHiddenSheets,editTab,groupSteps,saveGroup,workbookTabs} from "../adapters/office/xlsxSheetTabs.js";
import {XlsxShiftDialog,useLineDrag,type ShiftDraft} from "./XlsxShiftDialog";
import {shiftKind,shiftLabels,type ShiftCommand,type ShiftRequest} from "../adapters/office/xlsxShiftPlan.js";
import {editStructure} from "../adapters/office/xlsxShiftCells.js";
import {changeDimensions,columnName} from "../adapters/office/xlsxDimensions.js";
import {RibbonMenu} from "./HomeRibbon";
import {XlsxSizeDialog,initialChange,sizeLabels,type SizeDraft,type SizeCommand} from "./XlsxSizeDialog";
import {XlsxRangeEditor,rangeShortcut,type RangeDraft} from "./XlsxRangeEditor";
import {editSteps,rectangle,selectionText} from "../adapters/office/xlsxRangeEdit.js";
import {lineSteps,clearAnnotation} from "../adapters/office/xlsxRangeParts.js";
import {dateCommit,uses1904,setDateSystem} from "../adapters/office/xlsxDates.js";
import {useXlsxDates} from "./useXlsxDates";
import {defaultSeparators,parseCellInput} from "../adapters/office/xlsxCellInput.js";
import {XlsxInputSettings} from "./XlsxInputSettings";
import {assertExternalPreserved,readExternalIndex,type ExternalIndex} from "../adapters/office/xlsxExternalFunctions.js";
import {formulaCommit,originalOption} from "../adapters/office/xlsxFormulaOptions.js";
import {normalizeXlsxFormulaCaches,prepareXlsxForEditing} from "../adapters/office/xlsxFormulaCaches.js";
import {XlsxFunctionGallery} from "./XlsxFunctionGallery";
import {insertMath,readDestination,type Destination} from "../adapters/office/xlsxIntegerFunctions";
import { useEngineLifecycle } from "./useEngineLifecycle";
import { downloadName } from "../adapters/office/inputSafety.js";
import { useOfficeFile } from "./useOfficeFile";
import ko from "@betteroffice/xlsx-i18n/ko";
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { defineXlsxPlugin, type XlsxPluginSelection, EditorToolbar, XlsxEditor, type XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";
import { ChevronsUpDown, BarChart3, BookOpen, Copy, Check, Loader2, SlidersHorizontal } from "lucide-react";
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
  const [external,setExternal]=useState<ExternalIndex>({names:new Set(),records:[]});
  const [sheetNonce, setSheetNonce] = useState(0);
  const [loading, setLoading] = useState(true);
  const selection=useRef<XlsxPluginSelection>(null);
  const separators = useRef(defaultSeparators);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [syntaxHint,setSyntaxHint]=useState("");
  const [precisionWarning, setPrecisionWarning] = useState(false);
  useEffect(() => {
    separators.current = defaultSeparators;
    setSettingsOpen(false);
    setPrecisionWarning(false);
    setSyntaxHint("");
  }, [doc.id]);
  const [date1904,setDate1904]=useState(false);
  const tables=useMemo(()=>fileBytes?tableIndex(fileBytes):[],[fileBytes]);
  const [selectedTable,setSelectedTable]=useState<TableInfo>();
  const [tableDraft,setTableDraft]=useState<TableDraft|null>(null);
  useEffect(()=>{setTableDraft(null);setSelectedTable(undefined);},[fileBytes,canEdit]);
  function tableAt(sheetId:string,row:number,col:number) {
    return tables.find(t=>t.sheetId===sheetId && t.area.top<=row && row<=t.area.bottom && t.area.left<=col && col<=t.area.right);
  }
  function trackTable(current:XlsxPluginSelection) {
    if (!tables.length) return;
    const point=current?.cells?.anchor;
    setSelectedTable(point && current && !current.chartId?tableAt(current.sheetId,point.row,point.col):undefined);
  }
  const [filterDraft,setFilterDraft]=useState<FilterDraft|null>(null);
  useEffect(()=>setFilterDraft(null),[fileBytes,canEdit]);
  const [sortDraft,setSortDraft]=useState<SortDraft|null>(null);
  useEffect(()=>setSortDraft(null),[fileBytes,canEdit]);
  const [fillDraft,setFillDraft]=useState<FillDraft|null>(null);
  useEffect(()=>setFillDraft(null),[fileBytes,canEdit]);
  const [pasteDraft,setPasteDraft]=useState<PasteDraft|null>(null);
  const copiedRange=useRef<{sheetId:string;range:string}|null>(null);
  const copying=useRef<Promise<void>|null>(null);
  useEffect(()=>{setPasteDraft(null);copiedRange.current=null;},[fileBytes,canEdit]);
  const [alignment,setAlignment]=useState<AlignmentDraft|null>(null);
  useEffect(()=>setAlignment(null),[fileBytes,canEdit]);
  const [cellStyle,setCellStyle]=useState<(CellStyleDraft & {mode:"style"|"border"|"number"})|null>(null);
  useEffect(()=>setCellStyle(null),[fileBytes,canEdit]);
  const [calculation,setCalculation]=useState<CalculationDraft|null>(null);
  const iterateOnSave=useRef(false);
  useEffect(()=>{setCalculation(null);iterateOnSave.current=false;},[fileBytes,canEdit]);
  const [nameDraft,setNameDraft]=useState<NameDraft|null>(null);
  const spills=useMemo(()=>fileBytes?spillIndex(fileBytes):[],[fileBytes]);
  const originalNames=useMemo(()=>fileBytes?nameIndex(fileBytes):null,[fileBytes]);
  useEffect(()=>setNameDraft(null),[fileBytes,canEdit]);
  const tabInfo=useMemo(()=>fileBytes?workbookTabs(fileBytes,true):null,[fileBytes]);
  const sheetGroup=useRef<string[]>([]);
  const [tabDraft,setTabDraft]=useState<TabDraft|null>(null);
  useEffect(()=>setTabDraft(null),[fileBytes,canEdit]);
  const [shiftDraft,setShiftDraft]=useState<ShiftDraft|null>(null);
  useEffect(()=>setShiftDraft(null),[fileBytes,canEdit]);
  const [sizeDraft,setSizeDraft]=useState<SizeDraft|null>(null);
  const activeSheet=useRef("");
  useEffect(()=>setSizeDraft(null),[fileBytes,canEdit]);
  const [rangeDraft,setRangeDraft]=useState<RangeDraft|null>(null);
  useEffect(()=>setRangeDraft(null),[fileBytes,canEdit]);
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
    prepareEdit: async bytes=>{
      bytes=preserveSpills(bytes,spills);
      if (fileBytes && tables.length) bytes=await expandTableInputs(fileBytes,bytes,tables);
      if (iterateOnSave.current) {
        const policy=calculationPolicy(bytes);
        if (policy.iterate && policy.mode!=="manual") bytes=await calculateWorkbook(bytes,"",{...policy,scope:"all"});
      }
      if (tabInfo) assertHiddenSheets(tabInfo,bytes);
      if (originalNames) assertNamePreserved(originalNames,bytes);
      const selected=sheetGroup.current;
      const data=selected.length || tabInfo?.group.length ? saveGroup(bytes,selected) : bytes;
      return assertExternalPreserved(external,normalizeXlsxFormulaCaches(data));
    },
    onPrint: () => void commands?.execute("print", null),
    onFind: () => void commands?.execute("findReplace", null),
    onReplace: () => void commands?.execute("findReplace", null),
  });
  const dates=useXlsxDates(editorApiRef,selection,date1904,setMessage);
  const spillJob=useRef<AbortController|null>(null);
  useLayoutEffect(()=>()=>spillJob.current?.abort(),[fileBytes,canEdit]);
  const spillSheet=(id:string)=>spills[Number(/^sheet:(\d+)$/.exec(id)?.[1])];
  function handleSpill(input:string,field?:HTMLInputElement|HTMLTextAreaElement) {
    const api=editorApiRef.current;
    const selected=selection.current;
    const point=selected?.cells?.anchor;
    if (!api || !point || !selected) return false;
    const sheet=spillSheet(selected.sheetId);
    if (!sheet) return false;
    const cells=selected.cells;
    if (!field && cells && (point.row!==cells.focus.row || point.col!==cells.focus.col)) {
      if (!containsArray(sheet.arrays,cells)) return false;
      setSyntaxHint("배열이 포함된 범위입니다. 스필 앵커 한 셀을 선택하세요.");
      return true;
    }
    const decision=spillDecision(sheet.arrays,point,input);
    if (decision?.action==="refuse") {setSyntaxHint(decision.message);return true;}
    if (decision?.action!=="spill") return false;
    if (spillJob.current || saving || transforming) return true;
    // version() and save() would otherwise commit the pending scalar draft.
    // Keep its text in this request, and close only the active cell editor.
    field?.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape",code:"Escape",bubbles:true,cancelable:true}));
    const controller=new AbortController();
    spillJob.current=controller;
    setSyntaxHint("스필 범위를 확인하고 있습니다.");
    void (async()=>{
      try {
        const version=await api.version();
        const request={scope:"spill" as const,point:{row:point.row,col:point.col},input};
        await replaceSheet({api,version},bytes=>runCalculation(bytes,sheet.name,request,controller.signal,()=>{}),controller.signal);
        setSyntaxHint("");
      } catch (err) {
        if (!controller.signal.aborted) setSyntaxHint(err instanceof Error?err.message:"배열을 적용할 수 없습니다.");
      } finally {spillJob.current=null;}
    })();
    return true;
  }
  const [expanded,setExpanded]=useState<FormulaDraft|null>(null);
  const traceTarget=useRef<(TraceTarget & {version:string;end?:TraceTarget["point"]})|null>(null);
  const argumentSeparator=useRef(",");
  useEffect(()=>{setExpanded(null);traceTarget.current=null;},[fileBytes,canEdit]);
  useEffect(()=>{argumentSeparator.current=",";},[doc.id]);
  async function expandFormula(mode:"open"|"help"|"newline"|"reference",field:HTMLInputElement|HTMLTextAreaElement|null=null) {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming || expanded) return;
    try {
      const draft=await formulaDraft(api,selection.current,field,mode,argumentSeparator.current);
      if (api===editorApiRef.current) setExpanded(draft);
    } catch (e) {setSyntaxHint((e as Error).message);}
  }
  async function applyFormula(draft:FormulaDraft,input:string) {
    const {api,version,target,cell,sheet}=draft;
    if (saving || transforming || !canEdit || api!==editorApiRef.current) throw Error("편집 상태가 바뀌었습니다.");
    const ref=rectangle(target.range.a1);
    const point={row:ref.top,col:ref.left};
    const decision=spillDecision(spillSheet(target.sheetId)?.arrays??[],point,input)??formulaCommit(input);
    if (decision.action==="refuse") throw Error(decision.message);
    if (decision.action==="spill") {
      const controller=new AbortController();
      spillJob.current=controller;
      try {
        await replaceSheet(draft,bytes=>runCalculation(bytes,sheet.name,{scope:"spill",point,input},controller.signal,()=>{}),controller.signal);
      } finally {spillJob.current=null;}
      return;
    }
    const expression=decision.action==="replace"?decision.input:input;
    const result=await api.applyEdits({expectVersion:version,steps:[{op:"setFormulas",target,
      formulas:[[expression.slice(1)]],expect:{cells:[[{value:cell.value,formula:cell.formula}]]}}]});
    if (!result.ok) throw Error("수식과 대상 셀을 확인하세요. 문서가 바뀌었으면 셀을 다시 선택하세요.");
  }
  const selectionPlugins=useMemo(()=>[defineXlsxPlugin({
    id:"hanabok-formulas",
    beforeCellCommit:(_,cell) => tableAt(cell.sheetId,cell.row,cell.col)?.area.top===cell.row
      ? {action:"refuse" as const,message:"표 탭에서 표 구조를 열어 열 이름을 변경하세요."}
      : guardSpill(spillSheet(cell.sheetId)?.arrays??[],cell,cell.input) ?? (cell.kind === "formula"
      ? formulaCommit(cell.input) : dateCommit(cell.input,date1904) ?? parseCellInput(cell.input, separators.current)),
    createState:()=>({}),
    commands:(["row","column","trace","copy-range"] as const).map(axis=>({
      id:axis==="trace"||axis==="copy-range"?axis:"last-"+axis,
      label:axis==="copy-range"?"복사할 셀 범위 기억":axis==="trace"?"오류 셀 이동":axis==="row"?sizeLabels["xlsx.839"]:sizeLabels["xlsx.840"],
      mutatesDocument:false,
      async execute({navigation,snapshot}) {
        if (axis==="copy-range") {
          const current=snapshot.selection;
          copiedRange.current=current?.cells && !current.chartId
            ?{sheetId:current.sheetId,range:selectionText(current.cells)}:null;
          return {ok:true as const,status:"executed" as const};
        }
        if (axis==="trace") {
          const jump=traceTarget.current;
          if (jump) {
            const result=await navigation.selectCells({sheetId:jump.sheetId,selection:{anchor:jump.point,focus:jump.end??jump.point}},
              {expectVersion:jump.version,focus:true});
            if (result.ok) return {ok:true as const,status:"executed" as const};
          }
          return {ok:false as const,failure:{code:"missing-target",message:"참조 셀로 이동할 수 없습니다."}};
        }
        const selected=snapshot.selection;
        const sheetId=selected?.sheetId??snapshot.layout?.sheetId;
        if (!sheetId) return {ok:false as const,failure:{code:"missing-target",message:"시트를 선택하세요."}};
        const cell=selected?.cells?.anchor;
        const point={row:axis==="row"?1048575:cell?.row??0,col:axis==="column"?16383:cell?.col??0};
        const result=await navigation.selectCells({sheetId,selection:{anchor:point,focus:point}},
          {expectVersion:snapshot.version,focus:true});
        return result.ok?{ok:true as const,status:"executed" as const}:
          {ok:false as const,failure:{code:"missing-target",message:"마지막 셀로 이동할 수 없습니다."}};
      }
    })),
    initialize:({snapshot})=>{trackTable(snapshot.selection);selection.current=snapshot.selection;activeSheet.current=snapshot.layout?.sheetId??"";},
    onEvent:({snapshot},event)=>{
      selection.current=snapshot.selection;
      trackTable(snapshot.selection);
      if (event.type==="document-change") copiedRange.current=null;
      if (snapshot.layout) {
        activeSheet.current=snapshot.layout.sheetId;
      }
      if (event.type==="selection-change" || event.type==="selection-settle" || event.type==="document-change")
        void dates.previewSelection(snapshot.selection,date1904);
    },
  })],[date1904,spills,tables]);
  async function openShift(command:ShiftCommand,drag?:ShiftRequest) {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const current=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===(current?.sheetId??activeSheet.current));
      if (!sheet?.editable) throw Error("편집할 수 있는 시트를 선택하세요.");
      const cells=current?.cells;
      const {row,line}=shiftKind(command);
      const label=(p:{row:number;col:number})=>row?String(p.row+1):columnName(p.col+1);
      const start=cells?label(cells.anchor):row?"1":"A";
      const end=cells?label(cells.focus):start;
      const range=line?(start===end?start:start+":"+end):cells?selectionText(cells):"A1";
      setShiftDraft({api,name:sheet.name,version:read.version,request:drag??{command,range}});
    } catch(err) {setMessage(err instanceof Error?err.message:"셀 선택을 확인하세요.");}
  }
  const lineDrag=useLineDrag(canEdit&&!saving&&!transforming,request=>void openShift(request.command,request));
  const tabs=useSheetTabs(tabInfo,!!commands && canEdit && !saving && !transforming,markDirty,async(action,name,members)=>{
    const api=editorApiRef.current;
    if (!api) return;
    try {
      const version=await api.version();
      if (api!==editorApiRef.current) return;
      const cells=selection.current?.cells;
      setTabDraft({api,version,name,action,members,range:cells?selectionText(cells):"A1"});
    } catch {setMessage("시트 편집 상태를 확인하세요.");}
  });
  const tabOpener=useRef(tabs.start);
  useLayoutEffect(()=>{tabOpener.current=tabs.start;sheetGroup.current=tabs.group;});
  function rememberCopy() {
    const api=editorApiRef.current;
    copiedRange.current=null;
    if (!api) return;
    // Drain queued Shift+Arrow input before taking the plugin snapshot.
    const pending=api.version().then(async()=>{
      if (api===editorApiRef.current && copying.current===pending)
        await api.commands.execute("plugin:hanabok-formulas/copy-range",null);
    }).catch(()=>{}).finally(()=>{if (copying.current===pending) copying.current=null;});
    copying.current=pending;
  }
  async function openTable() {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const current=selection.current,point=current?.cells?.anchor;
      const info=current && point && tableAt(current.sheetId,point.row,point.col);
      if (!info || !point || !read.sheets.find(s=>s.sheetId===info.sheetId)?.editable)
        throw Error("편집할 표의 셀을 선택하세요.");
      setTableDraft({api,version:read.version,info,index:point.col-info.area.left});
    } catch(e) {setMessage(e instanceof Error?e.message:"표를 확인하세요.");}
  }
  async function openFilter(mode:FilterMode) {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("필터를 적용할 셀을 선택하세요.");
      const selectionRange=rectangle(selectionText(selected.cells));
      const bytes=await api.save();
      if (api!==editorApiRef.current || read.version!==await api.version()) throw Error("셀을 다시 선택하세요.");
      const current=selectionRange.count===1 || ["clear","clearColumn","reapply"].includes(mode)
        ?existingFilterRange(bytes,sheet.name):null;
      const area=current?rectangle(current):selectionRange;
      const col=selectionRange.left;
      const key=columnName((col>=area.left && col<=area.right?col:area.left)+1);
      setFilterDraft({api,bytes,version:read.version,name:sheet.name,range:area.a1,key,mode});
    } catch(e) {setMessage(e instanceof Error?e.message:"필터 범위를 확인하세요.");}
  }
  async function openSort(by:SortBy) {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("정렬할 셀을 선택하세요.");
      setSortDraft({api,version:read.version,name:sheet.name,range:selectionText(selected.cells),by});
    } catch(e) {setMessage(e instanceof Error?e.message:"정렬 범위를 확인하세요.");}
  }
  async function openAutoFill(mode:FillMode) {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("편집할 원본 셀을 먼저 선택하세요.");
      setFillDraft({api,version:read.version,name:sheet.name,source:selectionText(selected.cells),mode});
    } catch(e) {setMessage(e instanceof Error?e.message:"채울 범위를 확인하세요.");}
  }
  async function openPasteSpecial() {
    await copying.current;
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("붙여넣을 셀을 먼저 선택하세요.");
      const range=selectionText(selected.cells);
      const copy=copiedRange.current?.sheetId===sheet.sheetId?copiedRange.current:null;
      setPasteDraft({api,version:read.version,name:sheet.name,source:copy?.range??range,
        destination:copy && copy.range!==range?range:""});
    } catch(e) {setMessage(e instanceof Error?e.message:"붙여넣을 영역을 확인하세요.");}
  }
  const mergeOpener=useRef(openAlignment);
  useLayoutEffect(()=>{mergeOpener.current=openAlignment;});
  const ribbonCommands=useMemo(()=>{
    if (!commands) return null;
    const executeWithFeedback=async(id:string,args?:unknown)=>{
      if (id==="copy") rememberCopy();
      if (id==="merge") {
        await mergeOpener.current((args as {value?:string})?.value==="unmerge"?"unmerge":"merge");
        return {ok:true};
      }
      const action=id==="deleteSheet"?"delete":id==="renameSheet"?"rename":id==="insertSheet"?"insert":
        id==="moveSheet"?((args as {direction?:string})?.direction==="left"?"left":"right"):null;
      if (!action) return commands.executeWithFeedback!(id,args);
      tabOpener.current(action);
      return {ok:true};
    };
    return {...commands,executeWithFeedback,execute:async(id:string,args?:unknown)=>(await executeWithFeedback(id,args)).ok};
  },[commands]);
  async function openAlignment(initial?:"merge"|"unmerge") {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("맞춤을 적용할 셀을 먼저 선택하세요.");
      const range=selectionText(selected.cells),bytes=await api.save();
      const info=inspectStyle(bytes,sheet.name,range),merge=mergeInfo(bytes,sheet.name,range);
      if (api===editorApiRef.current && read.version===await api.version())
        setAlignment({api,version:read.version,name:sheet.name,sheetId:sheet.sheetId,range,info,merge,initial});
    } catch(err) {setMessage(err instanceof Error?err.message:"셀 맞춤을 읽을 수 없습니다.");}
  }
  async function openCellStyle(mode:"style"|"border"|"number"="style") {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const selected=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===selected?.sheetId);
      if (!sheet?.editable || !selected?.cells || selected.chartId) throw Error("스타일을 적용할 셀을 먼저 선택하세요.");
      const range=selectionText(selected.cells);
      const info=inspectStyle(await api.save(),sheet.name,range);
      if (api===editorApiRef.current && read.version===await api.version())
        setCellStyle({mode,api,version:read.version,name:sheet.name,range,info});
    } catch(err) {setMessage(err instanceof Error?err.message:"셀 서식을 읽을 수 없습니다.");}
  }
  async function openCalculation() {
    const api=editorApiRef.current;
    if (!api || !canEdit || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const id=selection.current?.sheetId??activeSheet.current;
      const sheet=read.sheets.find(item=>item.sheetId===id);
      if (!sheet) throw Error("계산할 시트를 선택하세요.");
      const policy=calculationPolicy(await api.save());
      if (api===editorApiRef.current && read.version===await api.version())
        setCalculation({api,version:read.version,name:sheet.name,policy});
    } catch(err) {setMessage(err instanceof Error?err.message:"계산 설정을 읽을 수 없습니다.");}
  }
  async function openNames(create=false) {
    const api=editorApiRef.current;
    if (!api || saving || transforming) return;
    try {
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const current=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===(current?.sheetId??activeSheet.current));
      const index=nameIndex(await api.save());
      if (api!==editorApiRef.current || read.version!==await api.version()) return;
      const active=index.sheets.findIndex(s=>s.name===sheet?.name);
      if (active<0) throw Error("시트를 먼저 선택하세요.");
      const reference=selectionRef(index.sheets[active].name,current?.cells?selectionText(current.cells):"A1");
      setNameDraft({api,version:read.version,index,active,reference,create:create&&canEdit&&!index.locked});
    } catch(err) {setMessage(err instanceof Error?err.message:"정의 이름을 불러오지 못했습니다.");}
  }
  async function replaceSheet({api,version}:{api:XlsxAsyncEditorApi;version:string},modify:(bytes:Uint8Array)=>Uint8Array|Promise<Uint8Array>,signal?:AbortSignal) {
    if (saving || transforming || !canEdit || api!==editorApiRef.current || version!==await api.version())
      throw Error("편집 상태가 변경되었습니다. 범위를 다시 선택하세요.");
    signal?.throwIfAborted();
    const before=preserveSpills(await api.save(),spills);
    signal?.throwIfAborted();
    if (originalNames) assertNamePreserved(originalNames,before);
    const changed=await modify(before);
    if (changed===before) throw Error("변경할 항목이 없습니다. 범위를 확인하세요.");
    if (tabInfo) assertHiddenSheets(tabInfo,changed);
    assertExternalPreserved(external,changed);
    if (version!==await api.version() || api!==editorApiRef.current) throw Error("문서가 변경되었습니다.");
    signal?.throwIfAborted();
    setCommands(null);
    editorApiRef.current=null;
    setFileBytes(changed);
    setSheetNonce(n=>n+1);
    markDirty();
  }
  async function openSize(command:SizeCommand) {
    const api=editorApiRef.current;
    if (!api || transforming || saving) return;
    try {
      if (command==="xlsx.839" || command==="xlsx.840") {
        const result=await api.commands.execute(command==="xlsx.839"?"plugin:hanabok-formulas/last-row":"plugin:hanabok-formulas/last-column",null);
        if (!result.ok) throw Error("마지막 셀로 이동할 수 없습니다.");
        return;
      }
      if (!canEdit) return;
      const read=await api.readCells({ranges:[]});
      if (!read.ok || api!==editorApiRef.current) return;
      const current=selection.current;
      const sheet=read.sheets.find(s=>s.sheetId===(current?.sheetId??activeSheet.current));
      if (!sheet?.editable) throw Error("편집할 수 있는 시트에서 셀을 선택하세요.");
      const cells=current?.cells;
      const row=["xlsx.831","xlsx.833","xlsx.835","xlsx.837"].includes(command);
      const change=initialChange(command,row?cells?.anchor.row??0:cells?.anchor.col??0,
        row?cells?.focus.row??0:cells?.focus.col??0);
      setSizeDraft({api,name:sheet.name,version:read.version,command,change});
    } catch(err) {setMessage(err instanceof Error?err.message:"행열 선택을 확인하세요.");}
  }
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
        if (tabInfo) assertHiddenSheets(tabInfo,nextBytes);
        if (originalNames) assertNamePreserved(originalNames,nextBytes);
        assertExternalPreserved(external,nextBytes);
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
    [canEdit, tabInfo, originalNames, external, markDirty, reportError, setMessage, transforming],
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
        if (tabInfo) assertHiddenSheets(tabInfo,nextBytes);
        if (originalNames) assertNamePreserved(originalNames,nextBytes);
        assertExternalPreserved(external,nextBytes);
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
    [canEdit, tabInfo, originalNames, external, markDirty, reportError, setMessage, transforming],
  );

  useEffect(() => {
    if (savedVersion.current === doc.version) return;
    savedVersion.current = null;
    const controller = new AbortController();
    const loadXlsx = async () => {
      setFailed(false);
      setFileBytes(null);
      setExternal({names:new Set(),records:[]});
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
          setExternal(readExternalIndex(bytes));
          rememberOriginal(buffer, etag);
          setDate1904(uses1904(bytes));
          setFileBytes(prepareXlsxForEditing(bytes));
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

  const StyleDialog=cellStyle?.mode==="number"?XlsxNumberFormatDialog:
    cellStyle?.mode==="border"?XlsxBorderDialog:XlsxCellStyleDialog;
  return (
    <section ref={editorRoot} data-office-editor={doc.id}
      className={
        fullScreen
          ? "bg-white flex flex-col flex-1 min-h-0 h-full w-full overflow-hidden"
          : "bg-white rounded-2xl border-2 border-emerald-200 overflow-hidden shadow-sm flex flex-col h-[calc(100vh-140px)] min-h-[640px]"
      }
    >
      {tableDraft && canEdit && tableDraft.api===editorApiRef.current &&
        <XlsxTablePane draft={tableDraft} busy={saving||transforming} close={()=>setTableDraft(null)}
          apply={request=>replaceSheet(tableDraft,bytes=>editTable(bytes,tableDraft.info.sheet,request))}/>}
      {filterDraft && canEdit && filterDraft.api===editorApiRef.current &&
        <XlsxFilterDialog draft={filterDraft} busy={saving||transforming} close={()=>setFilterDraft(null)}
          copy={async text=>{
            if (filterDraft.version!==await filterDraft.api.version() || filterDraft.api!==editorApiRef.current)
              throw Error("문서가 변경되었습니다. 범위를 다시 선택하세요.");
            if (!navigator.clipboard) throw Error("클립보드를 사용할 수 없습니다.");
            await navigator.clipboard.writeText(text);
            setMessage("표시된 셀을 복사했습니다.");
          }}
          apply={request=>replaceSheet(filterDraft,bytes=>applyFilter(bytes,filterDraft.name,request))}/>}
      {sortDraft && canEdit && sortDraft.api===editorApiRef.current &&
        <XlsxSortDialog draft={sortDraft} busy={saving||transforming} close={()=>setSortDraft(null)}
          apply={request=>replaceSheet(sortDraft,bytes=>sortDetails(bytes,sortDraft.name,request))}/>}
      {fillDraft && canEdit && fillDraft.api===editorApiRef.current &&
        <XlsxAutoFillDialog draft={fillDraft} busy={saving||transforming} close={()=>setFillDraft(null)}
          apply={request=>replaceSheet(fillDraft,bytes=>autoFill(bytes,fillDraft.name,request))}/>}
      {pasteDraft && canEdit && pasteDraft.api===editorApiRef.current &&
        <XlsxPasteSpecialDialog draft={pasteDraft} busy={saving||transforming} close={()=>setPasteDraft(null)}
          apply={request=>replaceSheet(pasteDraft,bytes=>pasteSpecial(bytes,pasteDraft.name,request))}/>}
      {alignment && canEdit && alignment.api===editorApiRef.current &&
        <XlsxAlignmentDialog draft={alignment} busy={saving||transforming} close={()=>setAlignment(null)}
          select={async()=>{
            const {left,top,right,bottom}=rectangle(alignment.merge.merged);
            traceTarget.current={sheetId:alignment.sheetId,version:alignment.version,point:{row:top,col:left},end:{row:bottom,col:right}};
            try {
              const result=await alignment.api.commands.execute("plugin:hanabok-formulas/trace",null);
              if (!result.ok) throw Error("병합 영역을 선택할 수 없습니다.");
            } finally {traceTarget.current=null;}
          }}
          apply={request=>replaceSheet(alignment,bytes=>"action" in request
            ?editMerge(bytes,alignment.name,alignment.range,request)
            :editStyle(bytes,alignment.name,alignment.range,request))}/>}
      {cellStyle && canEdit && cellStyle.api===editorApiRef.current &&
        <StyleDialog draft={cellStyle} busy={saving||transforming} close={()=>setCellStyle(null)}
          apply={patch=>replaceSheet(cellStyle,bytes=>editStyle(bytes,cellStyle.name,cellStyle.range,patch))}/>}
      {expanded && canEdit && expanded.api===editorApiRef.current && <XlsxFormulaEditor draft={expanded}
        helpers={FORMULA_HELPERS} saving={saving||transforming}
        onSeparator={value=>{argumentSeparator.current=value;}}
        close={()=>{setExpanded(null);if (expanded.api===editorApiRef.current) expanded.api.focus();}}
        apply={input=>applyFormula(expanded,input)}
        navigate={async target=>{
          traceTarget.current={...target,version:expanded.version};
          try {
            const result=await expanded.api.commands.execute("plugin:hanabok-formulas/trace",null);
            if (!result.ok) throw Error("오류 참조 셀로 이동할 수 없습니다.");
          } finally {traceTarget.current=null;}
        }}/>}
      {gallery&&canEdit&&gallery.api===editorApiRef.current&&<XlsxFunctionGallery api={gallery.api} dest={gallery.dest} bytes={fileBytes}
        close={()=>{setGallery(null);gallery.api.focus();}}
        apply={async(entry,args,replace,phonetics)=>{
          const {api,dest}=gallery;
          if (!canEdit||saving||transforming||api!==editorApiRef.current) throw Error("편집 상태를 확인하세요.");
          const message=await insertMath(api,dest,entry,args,replace,phonetics);
          if (entry.arity==="connectionError") return message+" · 외부 오류는 저장 시 원본 오류 형식을 확인합니다.";
          try {
            const read=await api.readCells({ranges:[dest.target]});
            if (read.ok) return message+" · "+dest.target.range.a1+" = "+read.ranges[0].cells[0][0].displayText;
          } catch { /* The formula was committed even if reading the result fails. */ }
          return message;
        }}/>}
      {calculation && canEdit && calculation.api===editorApiRef.current &&
        <XlsxCalculationDialog draft={calculation} saving={saving} close={()=>setCalculation(null)}
          apply={(request,signal,progress)=>replaceSheet(calculation,
            bytes=>runCalculation(bytes,calculation.name,request,signal,progress),signal)}/>}
      {nameDraft && nameDraft.api===editorApiRef.current &&
        <XlsxNamePane draft={nameDraft} canEdit={canEdit} saving={saving}
          close={()=>{setNameDraft(null);if(nameDraft.api===editorApiRef.current)nameDraft.api.focus();}}
          apply={change=>replaceSheet(nameDraft,bytes=>editName(bytes,change))}/>}
      {tabDraft && canEdit && tabInfo && tabDraft.api===editorApiRef.current &&
        <SheetDialog draft={tabDraft} info={tabInfo} saving={saving} close={()=>setTabDraft(null)}
          apply={async(value,range)=>{
            const {api,version,action,name,members}=tabDraft;
            if (action!=="group") return replaceSheet(tabDraft,bytes=>editTab(bytes,{action,name,value}));
            const read=await api.readCells({ranges:[]});
            if (!read.ok || saving || transforming || !canEdit || api!==editorApiRef.current || version!==read.version)
              throw Error("문서 상태가 변경되었습니다. 시트를 다시 선택하세요.");
            const steps=groupSteps(read.sheets,members,range,value,separators.current,date1904);
            const result=await api.applyEdits({expectVersion:version,steps});
            if (!result.ok) throw Error("그룹 입력을 적용하지 못했습니다. 범위와 수식을 확인하세요.");
            markDirty();
            setMessage(members.length+"개 시트에 입력했습니다.");
          }}/>}
      {sizeDraft && canEdit && sizeDraft.api===editorApiRef.current && <XlsxSizeDialog draft={sizeDraft} saving={saving}
        close={()=>{setSizeDraft(null);if (sizeDraft.api===editorApiRef.current) sizeDraft.api.focus();}}
        apply={change=>replaceSheet(sizeDraft,bytes=>changeDimensions(bytes,sizeDraft.name,change))}/>}
      {shiftDraft && canEdit && shiftDraft.api===editorApiRef.current &&
        <XlsxShiftDialog saving={saving} draft={shiftDraft}
          close={()=>{setShiftDraft(null);if (shiftDraft.api===editorApiRef.current) shiftDraft.api.focus();}}
          apply={request=>replaceSheet(shiftDraft,bytes=>editStructure(bytes,shiftDraft.name,request))}/>}
      {rangeDraft && canEdit && rangeDraft.api===editorApiRef.current &&
        <XlsxRangeEditor saving={saving} draft={rangeDraft} close={()=>{
          setRangeDraft(null);
          if (rangeDraft.api===editorApiRef.current) rangeDraft.api.focus();
        }} apply={async(action,area,text)=>{
          const {api,version,sheetId,name}=rangeDraft;
          const check=async()=>{
            if (saving || transforming || !canEdit || version!==await api.version() || api!==editorApiRef.current)
              throw Error("편집 상태가 바뀌었습니다. 셀을 다시 선택하세요.");
          };
          await check();
          if (action==="link" || action==="note") {
            const changed=clearAnnotation(await api.save(),name,area,action);
            if (tabInfo) assertHiddenSheets(tabInfo,changed);
            if (originalNames) assertNamePreserved(originalNames,changed);
            assertExternalPreserved(external,changed);
            await check();
            setCommands(null);
            editorApiRef.current=null;
            setFileBytes(changed);
            setSheetNonce(n=>n+1);
            markDirty();
            return;
          }
          const steps=action==="row" || action==="column"
            ? lineSteps(await api.save(),name,sheetId,area,action)
            : editSteps(sheetId,area,action,text,separators.current,date1904);
          if (api!==editorApiRef.current) throw Error("문서가 바뀌었습니다.");
          const result=await api.applyEdits({expectVersion:version,steps});
          if (!result.ok) throw Error("범위를 편집할 수 없습니다. 셀 보호와 선택 범위를 확인하세요.");
        }}/>}
      {settingsOpen && canEdit && <XlsxInputSettings current={separators.current} date1904={date1904} busy={transforming || saving}
        close={() => setSettingsOpen(false)}
        apply={async (next,system) => {
          const api=editorApiRef.current;
          if (!api || !canEdit || transforming || saving) return;
          if (system!==date1904) {
            setTransforming(true);
            try {
              const bytes=await api.save();
              if (api!==editorApiRef.current) return;
              const changed=setDateSystem(bytes,system);
              if (tabInfo) assertHiddenSheets(tabInfo,changed);
              if (originalNames) assertNamePreserved(originalNames,changed);
              assertExternalPreserved(external,changed);
              setCommands(null);
              editorApiRef.current=null;
              setDate1904(system);
              setFileBytes(changed);
              setSheetNonce(n=>n+1);
              markDirty();
            } catch(error) {
              setSettingsOpen(false);
              reportError(error);
              return;
            } finally {setTransforming(false);}
          }
          separators.current = next;
          setSettingsOpen(false);
          setPrecisionWarning(false);
        }}/>}
      <OfficeRibbon
        sheetSizes={<>
        <div className="hb-split hb-cell-actions">
          <button type="button" className="hb-key" aria-label="셀 삽입" title="셀 삽입 · 오른쪽으로"
            disabled={!canEdit||!commands||saving||transforming} onClick={()=>void openShift("xlsx.841")}>삽입</button>
          <RibbonMenu label="셀 삽입과 삭제 옵션" className="hb-arrow" disabled={!canEdit||!commands||saving||transforming}>
            {(Object.keys(shiftLabels) as ShiftCommand[]).map(id=>
              <button type="button" className="hb-key" key={id} data-command={id}
                onClick={()=>void openShift(id)}>{shiftLabels[id]}</button>)}
          </RibbonMenu>
        </div>
        <div className="hb-split">
          <button type="button" className="hb-key" aria-label="행 높이 설정" title="행 높이 설정"
            disabled={!canEdit||!commands||saving||transforming} onClick={() =>void openSize("xlsx.833")}>크기</button>
          <RibbonMenu label="행과 열 옵션" className="hb-arrow" disabled={!commands||saving||transforming}>
            {(Object.keys(sizeLabels) as SizeCommand[]).map(id=>
              <button type="button" className="hb-key" key={id} data-command={id}
                disabled={!canEdit && id!=="xlsx.839" && id!=="xlsx.840"}
                onClick={() =>void openSize(id)}>{sizeLabels[id]}</button>)}
          </RibbonMenu>
        </div></>}
        onInputSettings={() => setSettingsOpen(true)}
        onSheetAlignment={()=>void openAlignment()}
        onXlsxTable={selectedTable?()=>void openTable():undefined}
        filterTools={{modes:filterModes,open:mode=>void openFilter(mode)}}
        onSortDetails={by=>void openSort(by)}
        autoFillTools={{modes:fillModes,open:mode=>void openAutoFill(mode)}}
        onPasteSpecial={()=>void openPasteSpecial()}
        onNumberDetails={()=>void openCellStyle("number")}
        onSheetBorders={()=>void openCellStyle("border")}
        onStyles={()=>void openCellStyle()}
        onCalculation={()=>void openCalculation()}
        onDefinedNames={()=>void openNames()}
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
        commandAdapter={ribbonCommands}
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
                      onClick={() => tabs.start("duplicate")}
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
                      onClick={() => void openNames(true)}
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

      {canEdit && tabs.ui}
      {lineDrag.hint && <div role="status" className="absolute bottom-8 right-4 z-50 rounded-md bg-slate-900 px-3 py-2 text-sm text-white pointer-events-none">{lineDrag.hint}</div>}
      {dates.preview && <div role="status" className="bg-blue-50 px-3 py-1 text-xs text-blue-950">{dates.preview}</div>}
      {syntaxHint && <div role="status" data-testid="xlsx-syntax-hint" className="break-words bg-amber-50 px-3 py-1.5 text-xs text-amber-950">{syntaxHint}</div>}
      {precisionWarning && canEdit && <div role="status" className="flex items-center justify-between gap-2 bg-amber-50 px-3 py-1.5 text-xs text-amber-950">
        16자리 이상 정수는 정밀도 손실을 막기 위해 텍스트로 저장합니다.
        <button type="button" className="shrink-0 font-semibold underline" onClick={() => setPrecisionWarning(false)}>닫기</button>
      </div>}
      {external.names.size>0&&<p role="note" className="break-words bg-amber-50 px-3 py-1.5 text-xs text-amber-950">
        외부 데이터 함수는 실행하지 않습니다. 저장된 결과가 최신 값과 다를 수 있습니다. 수식과 결과가 변경되면 저장할 수 없습니다. · {[...external.names].join(", ")}
      </p>}
      {loading || !fileBytes ? (
        <div className="flex-1 min-h-0 p-12 text-center text-sm text-slate-500 flex items-center justify-center gap-2">
          {loading && <Loader2 className="w-4 h-4 animate-spin" />}
          {message}
        </div>
      ) : (
        <div ref={tabs.root} {...lineDrag.handlers} {...tabs.handlers} onKeyDownCapture={event => {
          if (tabs.key(event)) return;
          const typing=event.target instanceof HTMLElement && event.target.matches('input,textarea,[contenteditable="true"]');
          if (!typing && (event.ctrlKey||event.metaKey) && !event.nativeEvent.isComposing) {
            if (event.key.toLowerCase()==="c" && !event.altKey) rememberCopy();
            if (event.key.toLowerCase()==="v" && event.altKey && canEdit) {
              event.preventDefault();
              event.stopPropagation();
              void openPasteSpecial();
              return;
            }
          }
          if (event.key==="Escape") {spillJob.current?.abort();dates.trackInput("");setSyntaxHint("");}
          const field=event.target;
          if (canEdit && !event.nativeEvent.isComposing && (field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) &&
              field.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')) {
            const mode=(event.ctrlKey||event.metaKey)&&event.shiftKey&&event.key.toLowerCase()==="u"?"open":
              !field.value.startsWith("=")?null:event.key==="F4"?"reference":event.key==="F1"?"help":
              event.key==="Enter"&&event.altKey?"newline":null;
            if (mode) {
              event.preventDefault();
              event.stopPropagation();
              void expandFormula(mode,field);
              return;
            }
          }
          if (canEdit && event.key==="Delete" && !(field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) &&
              handleSpill("")) {event.preventDefault();event.stopPropagation();return;}
          if (canEdit && !event.nativeEvent.isComposing && (event.key==="Enter" || event.key==="Tab") &&
              (field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) &&
              field.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')) {
            if (handleSpill(field.value,field)) {event.preventDefault();event.stopPropagation();return;}
            const issue=formulaIssue(field.value);
            if (issue) {
              event.preventDefault();
              event.stopPropagation();
              field.setSelectionRange(issue.offset,issue.offset+1);
              setSyntaxHint(issue.message);
              return;
            }
            setSyntaxHint("");
          }
          dates.copyDate(event);
          const api=editorApiRef.current;
          if (api && canEdit && !transforming)
            void rangeShortcut(event,api,()=>selection.current,draft=>{
              if (api===editorApiRef.current) setRangeDraft(draft);
            }).catch(error=>setMessage(error.message));
        }} onBlurCapture={()=>setSyntaxHint("")} onFocusCapture={event=>{
          const field=event.target;
          if ((field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) &&
              field.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')) {
            const expression=field.value.slice(1);
            const source=originalSpill(expression);
            const original=originalIntersection(expression);
            if (source) setSyntaxHint("배열 원본 수식 · ="+source);
            else if (original!==expression) setSyntaxHint("교집합 원본 수식 · ="+original);
            else {
              const entered=originalOption(expression);
              if (entered!==expression) setSyntaxHint("원본 수식 · ="+entered);
            }
          }
        }} onInputCapture={event => {
          const field = event.target;
          if (field instanceof HTMLElement && field.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')) {
            const value = field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement ? field.value : field.textContent || "";
            setSyntaxHint(formulaIssue(value)?.message??"");
            dates.trackInput(value);
            setPrecisionWarning(!!parseCellInput(value, separators.current).precision);
          }
        }} className="hanabok-office-canvas flex-1 min-h-0 w-full h-full overflow-hidden flex flex-col [&>*]:flex-1 [&>*]:min-h-0 [&>*]:w-full [&>*]:h-full">
          <XlsxEditor
            plugins={selectionPlugins}
            toolbar={<div className="flex w-full min-w-0 items-center">
              <div className="min-w-0 flex-1"><EditorToolbar.FormulaBar /></div>
              {canEdit&&<button type="button" aria-label="수식 편집 펼치기" title="수식 편집 펼치기 · Ctrl+Shift+U"
                className="mx-1 rounded p-1 text-slate-600 hover:bg-emerald-50 hover:text-emerald-800 focus-visible:outline-2 focus-visible:outline-emerald-700"
                onMouseDown={e=>e.preventDefault()} onClick={e=>{
                  const field=e.currentTarget.ownerDocument.activeElement;
                  void expandFormula("open",(field instanceof HTMLInputElement||field instanceof HTMLTextAreaElement) &&
                    field.matches('[data-testid="xlsx-formula-input"],[data-testid="xlsx-cell-editor"]')?field:null);
                }}><ChevronsUpDown size={16}/></button>}
            </div>}
            showSheetHeaders
            key={`${doc.id}-${sheetNonce}-${engine.attempt}`}
            className="w-full h-full"
            style={{ width: "100%", height: "100%" }}
            file={fileBytes}
            fileName={`${doc.title}.xlsx`}
            i18n={ko}
            readOnly={!canEdit}
            downloadOnSave={false}
            onDocumentChange={() => {iterateOnSave.current=true;markDirty(); void dates.formatDuration();}}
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
        extraText={(autoSaveEnabled ? "자동 저장 활성" : "수동 저장")+" · Ctrl+S 저장"+(canEdit?" · Ctrl+Enter 셀 범위 편집":"")}
        onZoom={(scale) => void commands?.execute("zoom", { scale })}
      />
    </section>
  );
}
