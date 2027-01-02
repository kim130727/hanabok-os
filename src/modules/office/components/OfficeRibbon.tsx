import type {FilterTools} from "./XlsxFilterDialog";
import type {SortBy} from "../adapters/office/xlsxSortDetails.js";
import type {AutoFillTools} from "./XlsxAutoFillDialog";
import type {AutoKind} from "../adapters/office/docxAutoFields";
import type {Kind as InfoKind} from "../adapters/office/docxInfoFields";
import type {Mode as WrapMode} from "../adapters/office/docxPictureWrap";
import type {Action as StructureAction} from "../adapters/office/docxStructure";
import type {Side} from "../adapters/office/docxBorders";
import { CollaborationStatus, type CollaborationStatusProps } from "./CollaborationStatus";
import { useRibbonHints } from "./useOfficeFocus";
import { composing, disabledReason, searchRibbon } from "../adapters/office/commandRouting";
import { VersionComparison, type VersionPort } from "./VersionComparison";
import { DraftRecovery, type RecoveryPort } from "./DraftRecovery";
import { DocumentProperties, type PropertiesPort } from "./DocumentProperties";
import { DocxRibbon } from "./DocxRibbon";
import { XlsxRibbon } from "./XlsxRibbon";
import { PptxRibbon } from "./PptxRibbon";
import { HomeRibbon, ShapeGallery } from "./HomeRibbon";
import { createContext, useContext, useEffect, useRef, useMemo, useReducer, useState } from "react";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Circle,
  Clipboard,
  ClipboardPaste,
  Columns,
  Copy,
  Diamond,
  Download,
  Eraser,
  ExternalLink,
  FileCheck2,
  FilePlus2,
  FileSpreadsheet,
  FileText,
  Grid,
  Highlighter,
  Image,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Layers,
  Link2,
  List,
  ListOrdered,
  Loader2,
  Maximize2,
  MessageSquare,
  MousePointer2,
  Paintbrush,
  Pencil,
  Pentagon,
  Printer,
  Redo2,
  Replace,
  Save,
  Scissors,
  Search,
  Send,
  Settings2,
  ShieldAlert,
  Sparkles,
  Square,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  Trash2,
  Triangle,
  Type,
  Underline,
  Undo2,
  WrapText,
  X,
  ZoomIn,
} from "lucide-react";
import { officeCommands, type RibbonAction } from "../adapters/office/ribbonCommands";
import {
  buildActionLookup,
  RIBBON_TAB_LAYOUTS,
  type RibbonEngineKey,
  type RibbonLayoutGroup,
} from "../adapters/office/ribbonLayouts";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";

export interface WorkspaceChromeContextValue {
  chromeCollapsed: boolean;
  setChromeCollapsed: (next: boolean | ((prev: boolean) => boolean)) => void;
}

export const WorkspaceChromeContext = createContext<WorkspaceChromeContextValue | null>(null);

export interface OfficeRibbonProps {
  docTypeBadge: string;
  badgeColorClass: string;
  title: string;
  version: number;
  engineLabel: string;
  canEdit: boolean;
  saving?: boolean;
  loading?: boolean;
  statusTone?: "idle" | "working" | "ok" | "error";
  statusMessage: string;
  commandAdapter?: ChurchOfficeCommandAdapter | null;
  downloadUrl?: string;
  onDownload?: () => void;
  versions?: VersionPort;
  recovery?: RecoveryPort;
  properties?: PropertiesPort;
  onCopy?: () => void;
  onSave?: () => void;
  onPrint?: () => void;
  onVerify?: () => void;
  onApplyFields?: () => void;
  onSubmitApproval?: () => void;
  onSwitchOnlyOffice?: () => void;
  onCreateNew?: () => void;
  onRename?: () => void;
  onDelete?: () => void;
  onClose: () => void;
  onSpacing?: (mode:'spacing'|'tabs')=>void; onLists?: ()=>void; autoFillTools?: AutoFillTools; onPasteSpecial?: ()=>void; onNumberDetails?: ()=>void; onSheetAlignment?: ()=>void; onSheetBorders?: ()=>void; onStyles?: ()=>void; onScriptFonts?: (mode:'fonts'|'typography')=>void;
  underlineMenu?: React.ReactNode;
  onSections?: ()=>void;
  onStructure?: (action:StructureAction)=>void;
  copyRestricted?: boolean;
  onInputSettings?: () => void;
  onXlsxTable?: ()=>void;
  filterTools?: FilterTools;
  onSortDetails?: (by:SortBy)=>void;
  onCalculation?: ()=>void;
  onDefinedNames?: ()=>void;
  onMathFunctions?: ()=>void;
  onConversion?: (mode:"import"|"export"|"review")=>void;
  onAdvancedFind?: ()=>void;
  onLanguage?: ()=>void;
  onMath?: ()=>void;
  onProtection?: ()=>void;
  onMailMerge?: ()=>void;
  onControls?: ()=>void;
  onComments?: ()=>void;
  onRevisions?: ()=>void;
  onNotes?: ()=>void;
  onIndex?: ()=>void;
  onToc?: ()=>void;
  onAutoField?: (kind:AutoKind)=>void;
  onInfoField?: (kind:InfoKind)=>void;
  onReferences?: ()=>void;
  onArrange?: ()=>void;
  onFloatingShape?: ()=>void;
  onEffects?: ()=>void;
  onFormat?: (insert:boolean)=>void;
  onAnchor?: ()=>void;
  onWrap?: (mode?:WrapMode)=>void;
  pictureHit?:boolean;
  onTableData?: ()=>void;
  onTableStyle?: ()=>void;
  onBorders?: (side:Side)=>void;
  onCellSize?: ()=>void;
  tableHit?:boolean;
  onFloatTable?: ()=>void;
  onHeaders?: ()=>void;
  onLineNumbers?: ()=>void;
  onPageLayout?: ()=>void;
  onDirection?: () => void;
  sheetSizes?: React.ReactNode;
  extraControls?: React.ReactNode;
  compact?: boolean;
  unsaved?: boolean;
}

/**
 * 명령 레이블/ID에 대응하는 MIT Lucide 아이콘과 색상 스와치를 반환한다.
 * (Microsoft 독점 아이콘을 사용하지 않고 100% MIT Lucide 아이콘만 사용)
 */
function getActionVisual(label: string, id: string): {
  icon?: React.ReactNode;
  swatch?: string;
  iconOnly?: boolean;
} {
  switch (id) {
    case "bold":
      return { icon: <Bold className="w-3.5 h-3.5" />, iconOnly: true };
    case "italic":
      return { icon: <Italic className="w-3.5 h-3.5" />, iconOnly: true };
    case "underline":
      return { icon: <Underline className="w-3.5 h-3.5" />, iconOnly: true };
    case "strikethrough":
      return { icon: <Strikethrough className="w-3.5 h-3.5" />, iconOnly: true };
    case "superscript":
      return { icon: <Superscript className="w-3.5 h-3.5" />, iconOnly: true };
    case "subscript":
      return { icon: <Subscript className="w-3.5 h-3.5" />, iconOnly: true };
    case "clearFormatting":
    case "clearContents":
      return { icon: <Eraser className="w-3.5 h-3.5" /> };
    case "cut":
      return { icon: <Scissors className="w-3.5 h-3.5" /> };
    case "copy":
      return { icon: <Copy className="w-3.5 h-3.5" /> };
    case "paste":
      return { icon: <ClipboardPaste className="w-3.5 h-3.5" /> };
    case "pasteAsPlainText":
    case "pastePlainText":
      return { icon: <Clipboard className="w-3.5 h-3.5" /> };
    case "paintFormat":
      return { icon: <Paintbrush className="w-3.5 h-3.5" /> };
    case "bulletList":
      return { icon: <List className="w-3.5 h-3.5" />, iconOnly: true };
    case "numberedList":
      return { icon: <ListOrdered className="w-3.5 h-3.5" />, iconOnly: true };
    case "indent":
      return { icon: <IndentIncrease className="w-3.5 h-3.5" />, iconOnly: true };
    case "outdent":
      return { icon: <IndentDecrease className="w-3.5 h-3.5" />, iconOnly: true };
    case "alignment":
    case "horizontalAlignment":
      if (label.includes("왼쪽")) return { icon: <AlignLeft className="w-3.5 h-3.5" />, iconOnly: true };
      if (label.includes("가운데")) return { icon: <AlignCenter className="w-3.5 h-3.5" />, iconOnly: true };
      if (label.includes("오른쪽")) return { icon: <AlignRight className="w-3.5 h-3.5" />, iconOnly: true };
      if (label.includes("양쪽")) return { icon: <AlignJustify className="w-3.5 h-3.5" />, iconOnly: true };
      return { icon: <AlignLeft className="w-3.5 h-3.5" /> };
    case "textWrapping":
      return { icon: <WrapText className="w-3.5 h-3.5" /> };
    case "insertTable":
    case "tableAction":
    case "tableInsert":
    case "tableDelete":
      return { icon: <Table2 className="w-3.5 h-3.5" /> };
    case "insertImage":
    case "imageWrap":
    case "imageProperties":
      return { icon: <Image className="w-3.5 h-3.5" /> };
    case "insertLink":
      return { icon: <Link2 className="w-3.5 h-3.5" /> };
    case "insertTOC":
      return { icon: <FileText className="w-3.5 h-3.5" /> };
    case "commentsSidebar":
    case "proposalsPanel":
      return { icon: <MessageSquare className="w-3.5 h-3.5" /> };
    case "find":
    case "findReplace":
      return { icon: <Search className="w-3.5 h-3.5" /> };
    case "replace":
      return { icon: <Replace className="w-3.5 h-3.5" /> };
    case "pageSetup":
      return { icon: <Settings2 className="w-3.5 h-3.5" /> };
    case "insertPageBreak":
    case "insertSectionBreakNextPage":
    case "insertSectionBreakContinuous":
      return { icon: <Columns className="w-3.5 h-3.5" /> };
    case "tableGridlines":
    case "borderPreset":
      return { icon: <Grid className="w-3.5 h-3.5" /> };
    case "print":
      return { icon: <Printer className="w-3.5 h-3.5" /> };
    case "exportPng":
      return { icon: <Download className="w-3.5 h-3.5" /> };
    case "zoom":
      return label === "화면 맞춤"
        ? { icon: <Maximize2 className="w-3.5 h-3.5" /> }
        : { icon: <ZoomIn className="w-3 h-3" /> };
    case "reviewAccept":
      return { icon: <Check className="w-3.5 h-3.5 text-emerald-600" /> };
    case "reviewReject":
      return { icon: <X className="w-3.5 h-3.5 text-rose-600" /> };
    case "insertSlide":
    case "duplicateSlide":
      return { icon: <FilePlus2 className="w-3.5 h-3.5" /> };
    case "deleteSlide":
    case "deleteObject":
    case "deleteSheet":
    case "deleteRows":
    case "deleteColumns":
      return { icon: <Trash2 className="w-3.5 h-3.5" /> };
    case "insertSheet":
    case "renameSheet":
    case "moveSheet":
      return { icon: <FileSpreadsheet className="w-3.5 h-3.5" /> };
    case "zOrder":
      return { icon: <Layers className="w-3.5 h-3.5" /> };
    case "tool":
      if (label === "선택") return { icon: <MousePointer2 className="w-3.5 h-3.5" /> };
      if (label === "텍스트 상자") return { icon: <Type className="w-3.5 h-3.5" /> };
      if (label.includes("사각형")) return { icon: <Square className="w-3.5 h-3.5" /> };
      if (label === "타원") return { icon: <Circle className="w-3.5 h-3.5" /> };
      if (label === "삼각형") return { icon: <Triangle className="w-3.5 h-3.5" /> };
      if (label === "마름모") return { icon: <Diamond className="w-3.5 h-3.5" /> };
      if (label === "오각형") return { icon: <Pentagon className="w-3.5 h-3.5" /> };
      return {};
    case "textColor":
      return {
        swatch: label.includes("빨강") ? "#dc2626" : label.includes("흰색") ? "#ffffff" : "#1b3c73",
      };
    case "highlightColor":
      return {
        icon: <Highlighter className="w-3.5 h-3.5" />,
        swatch: label.includes("노랑") ? "#fde047" : undefined,
      };
    case "fillColor":
    case "shapeFill":
      return {
        swatch: label.includes("하늘")
          ? "#e8f0fe"
          : label.includes("노랑")
          ? "#fef3c7"
          : label.includes("민트")
          ? "#44b592"
          : label.includes("네이비")
          ? "#1b3c73"
          : undefined,
      };
    case "shapeStrokeColor":
      return { swatch: label.includes("네이비") ? "#1b3c73" : undefined };
    default:
      return {};
  }
}

/**
 * 하나복오피스 MS Office 스타일 통합 리본 메뉴.
 * - 상단 하나복 네이비(#1b3c73) 탭 바(빠른 실행 저장/실행취소/다시실행 + 파일/홈/삽입/디자인/레이아웃/검토/보기 + 명령 검색)
 * - 하단 2단 그룹형 리본 패널(하단 그룹명 라벨 + 세로 구분선 + MIT Lucide 아이콘 + 워드 스타일 갤러리 카드)
 */
export function OfficeRibbon({
  docTypeBadge,
  badgeColorClass,
  title,
  version,
  engineLabel,
  canEdit,
  saving = false,
  loading = false,
  statusTone = "ok",
  statusMessage,
  commandAdapter,
  downloadUrl,
  onDownload,
  versions,
  recovery,
  properties,
  onCopy,
  onSave,
  onPrint,
  onVerify,
  onApplyFields,
  onSubmitApproval,
  onSwitchOnlyOffice,
  onCreateNew,
  onRename,
  onDelete,
  onClose,
  onSpacing,
  onLists,
  onXlsxTable,
  filterTools,
  onSortDetails,
  autoFillTools,
  onPasteSpecial,
  onNumberDetails,
  onSheetAlignment,
  onSheetBorders,
  onStyles,
  onScriptFonts,
  underlineMenu,
  onSections,
  onStructure,
  copyRestricted, onInputSettings, onCalculation, onDefinedNames, onMathFunctions, onConversion, onAdvancedFind, onLanguage, onMath, onProtection, onMailMerge, onControls, onComments, onRevisions, onNotes, onIndex, onToc, onAutoField, onInfoField, onReferences, onArrange, onFloatingShape, onEffects, onFormat, onAnchor, onWrap,
  pictureHit,
  onTableData,
  onTableStyle,
  onBorders,
  onCellSize,
  tableHit,
  onFloatTable,
  onHeaders,
  onLineNumbers,
  onPageLayout,
  onDirection,
  sheetSizes, extraControls,
  compact = false,
  unsaved = false,
}: OfficeRibbonProps) {
  const [showRecovery, setShowRecovery] = useState(false);
  const [showProperties, setShowProperties] = useState(false);
  const [activeTab, setActiveTab] = useState<string>("home");
  const workspaceChrome = useContext(WorkspaceChromeContext);
  const [localCollapsed, setLocalCollapsed] = useState(false);
  const headerCollapsed = workspaceChrome ? workspaceChrome.chromeCollapsed : localCollapsed;
  const setHeaderCollapsed = workspaceChrome ? workspaceChrome.setChromeCollapsed : setLocalCollapsed;
  const [query, setQuery] = useState("");
  const [failure, setFailure] = useState("");
  const [, refresh] = useReducer((n: number) => n + 1, 0);
  useEffect(() => commandAdapter?.subscribe(refresh), [commandAdapter]);

  const rawEngine = commandAdapter?.getCapabilities().engine;
  const engineKey: RibbonEngineKey | null =
    rawEngine && rawEngine !== "rhwp" && rawEngine in RIBBON_TAB_LAYOUTS
      ? (rawEngine as RibbonEngineKey)
      : null;

  const layoutTabs = engineKey ? RIBBON_TAB_LAYOUTS[engineKey].filter(tab => {
    if (tab.key === "data") return !!onSortDetails;
    if (tab.key === "formulas") return !!onMathFunctions;
    if (tab.key === "mailings") return !!onMailMerge;
    if (tab.key === "developer") return !!onControls;
    if (tab.key === "picture") return pictureHit || commandAdapter?.canExecute("imageTransform", { action: "flipH" });
    if (tab.key === "table") return engineKey==="betteroffice-xlsx"?!!onXlsxTable:tableHit || commandAdapter?.canExecute("tableAction", "selectTable");
    return true;
  }) : null;
  const lostContext = (activeTab === "table" || activeTab === "picture")
    && !layoutTabs?.some(tab => tab.key === activeTab);
  useEffect(() => { if (lostContext) setActiveTab("home"); }, [lostContext]);
  const actionLookup = useMemo(
    () => (engineKey ? buildActionLookup(officeCommands[engineKey]) : new Map<string, RibbonAction>()),
    [engineKey],
  );
  const allActions = useMemo(
    () => (engineKey ? (Object.values(officeCommands[engineKey]).flat() as RibbonAction[]).filter(([,id])=>!copyRestricted||id!=="copy") : []),
    [engineKey,copyRestricted],
  );

  // MS Office 순서: 파일(좌측) -> 홈 -> 삽입 -> (디자인) -> (레이아웃) -> 검토 -> 보기
  const tabs: { key: string; label: string; isFile?: boolean }[] = layoutTabs
    ? [
        { key: "file", label: onSubmitApproval ? "파일·결재" : "파일", isFile: true },
        ...layoutTabs.map((t) => ({ key: t.key, label: t.label })),
      ]
    : [
        { key: "file", label: onSubmitApproval ? "파일·결재" : "파일", isFile: true },
        { key: "home", label: "홈" },
        ...(onVerify || onPrint ? [{ key: "review", label: "검토·서식" }] : []),
      ];

  const busy = loading || saving;
  const canUndo = canEdit && !busy && commandAdapter?.canExecute("undo");
  const canRedo = canEdit && !busy && commandAdapter?.canExecute("redo");
  const canSave = Boolean(canEdit && onSave && !busy);
  const term = engineKey ? query.trim().toLowerCase() : "";

  const quickCommands = useMemo(() => {
    const items: { label: string; keywords: string; disabled?: boolean; onRun: () => void }[] = [];
    if (onSave) items.push({ label: "저장", keywords: "save 저장", disabled: !canSave, onRun: onSave });
    if (onPrint) items.push({ label: "인쇄 · PDF", keywords: "print pdf 인쇄 출력", disabled: busy, onRun: onPrint });
    if (onDownload) items.push({ label: "원본 다운로드", keywords: "download 다운로드 내보내기", disabled: saving, onRun: onDownload });
    if (onSubmitApproval) items.push({ label: "전자결재 상신", keywords: "approval 전자결재 상신", disabled: !canEdit || loading, onRun: onSubmitApproval });
    if (onInputSettings) items.push({label:"환경 · 숫자 입력",keywords:"소수 천 단위 구분자 로캘",disabled:busy || !canEdit,onRun:onInputSettings});
    if (onXlsxTable && engineKey==="betteroffice-xlsx") items.push({label:"표 구조",keywords:"자동 확장 행 열 이름 삭제 머리글 총계 필터",disabled:busy || !canEdit,onRun:onXlsxTable});
    if (filterTools && engineKey==="betteroffice-xlsx") {
      for (const [mode,label] of filterTools.modes.slice(10))
        items.push({label,keywords:"데이터 날짜 필터 "+label,disabled:busy || !canEdit,onRun:()=>filterTools.open(mode)});
    }
    if (filterTools && engineKey==="betteroffice-xlsx") items.push({label:"고급 필터",keywords:"데이터 빈 셀 AND OR 상위 하위 백분율 평균 초과 셀 색 아이콘 해제",disabled:busy || !canEdit,onRun:()=>filterTools.open("blank")});
    if (onSortDetails && engineKey==="betteroffice-xlsx") items.push({label:"정렬 상세",keywords:"데이터 정렬 셀 색상 글자색 아이콘 사용자 지정 목록 왼쪽 대소문자 숫자 문자열 빈 셀 오류값 병합",disabled:busy || !canEdit,onRun:()=>onSortDetails("value")});
    if (autoFillTools && engineKey==="betteroffice-xlsx") {
      for (const [mode,label] of autoFillTools.modes) items.push({label:"자동 채우기 · "+label,keywords:"채우기 연속 데이터 "+label,
        disabled:busy || !canEdit,onRun:()=>autoFillTools.open(mode)});
    }
    if (onPasteSpecial && engineKey==="betteroffice-xlsx") items.push({label:"선택 붙여넣기",keywords:"붙여넣기 연산 더하기 빼기 곱하기 나누기 값 수식 숫자 형식 열 너비 테두리 제외 메모 유효성 검사",disabled:busy || !canEdit,onRun:onPasteSpecial});
    if (onNumberDetails && engineKey==="betteroffice-xlsx") items.push({label:"숫자 형식 세부",keywords:"표시 형식 서식 문자열 백슬래시 인용 별표 공백 퍼센트 음수 괄호 빨간색 0 숨김 텍스트 접두사 소수 유효 숫자 분수 조건부 로캘 날짜 경과 시간",disabled:busy || !canEdit,onRun:onNumberDetails});
    if (onSheetAlignment && engineKey==="betteroffice-xlsx") items.push({label:"맞춤과 병합",keywords:"선택 영역 가운데 양쪽 분산 정렬 축소 읽기 방향 셀 복사 행 열 삽입",disabled:busy || !canEdit,onRun:onSheetAlignment});
    if (onSheetBorders && engineKey==="betteroffice-xlsx") items.push({label:"테두리 상세",keywords:"이중 굵은 가는 점선 대각선 RGB 테마 선 색 회전 세로 쓰기 정렬",disabled:busy || !canEdit,onRun:onSheetBorders});
    if (onStyles && engineKey==="betteroffice-xlsx") items.push({label:"셀 스타일",keywords:"테마 글꼴 자동 위첨자 아래첨자 회계 밑줄 채우기 색조 중복 합치기",disabled:busy || !canEdit,onRun:onStyles});
    if (onCalculation) items.push({label:"계산 옵션",keywords:"수식 재계산 자동 반복 현재 시트 계산 캐시 무효화 의존성 데이터 표",disabled:busy || !canEdit,onRun:onCalculation});
    if (onDefinedNames) items.push({ label: "이름 관리자", keywords: "excel defined name 수식 범위 이름 정의", disabled: busy, onRun: onDefinedNames });
    if (onMathFunctions) items.push({ label: "함수 모음", keywords: "formula function excel 수식 함수 수학 통계 람다 배열 달력 금융 채권 이표 수익률 듀레이션", disabled: busy || !canEdit, onRun: onMathFunctions });
    if (onToc) items.push({ label: "자동 목차", keywords: "toc 목차 차례", disabled: busy || !canEdit, onRun: onToc });
    if (onMath) items.push({ label: "수식 갤러리 (OMML)", keywords: "math equation omml 수식 분수 근호", disabled: busy || !canEdit, onRun: onMath });
    if (onLanguage) items.push({ label: "언어 · 맞춤법 검사", keywords: "spell language dictionary 맞춤법 언어 사전 자동 고침", disabled: busy || !canEdit, onRun: onLanguage });
    if (onProtection) items.push({ label: "문서 보호", keywords: "protect lock 보호 잠금 권한", disabled: busy, onRun: onProtection });
    if (onHeaders) items.push({ label: "머리글 · 바닥글", keywords: "header footer 머리글 바닥글 쪽번호", disabled: busy || !canEdit, onRun: onHeaders });
    if (onSections) items.push({ label: "구역 · 용지 설정", keywords: "section paper 구역 용지 쪽번호", disabled: busy || !canEdit, onRun: onSections });
    if (onPageLayout) items.push({ label: "페이지 여백 · 제본", keywords: "page margin grid 여백 제본 격자", disabled: busy || !canEdit, onRun: onPageLayout });
    if (onLineNumbers) items.push({ label: "줄 번호 · 인쇄 미리보기", keywords: "line number 줄 번호", disabled: busy || !canEdit, onRun: onLineNumbers });
    if (onNotes) items.push({ label: "각주 · 미주", keywords: "footnote endnote 각주 미주", disabled: busy || !canEdit, onRun: onNotes });
    if (onIndex) items.push({ label: "색인 · 참고문헌", keywords: "index citation bibliography 색인 인용 참고문헌", disabled: busy || !canEdit, onRun: onIndex });
    if (onReferences) items.push({ label: "북마크 · 상호 참조", keywords: "bookmark cross reference 북마크 책갈피 상호 참조", disabled: busy || !canEdit, onRun: onReferences });
    if (onRevisions) items.push({ label: "변경 추적 · 검토", keywords: "revision track changes 변경 추적 승인 거부", disabled: busy, onRun: onRevisions });
    if (onComments) items.push({ label: "댓글 관리", keywords: "comment 댓글 메모 답글", disabled: busy, onRun: onComments });
    if (onFloatingShape) items.push({ label: "부동 도형 · 텍스트 상자", keywords: "shape textbox 도형 텍스트 상자", disabled: busy || !canEdit, onRun: onFloatingShape });
    if (onMailMerge) items.push({ label: "편지 병합 (CSV/XLSX)", keywords: "mail merge 편지 병합 대량", disabled: busy || !canEdit, onRun: onMailMerge });
    if (onControls) items.push({ label: "콘텐츠 컨트롤", keywords: "content control 양식 컨트롤", disabled: busy || !canEdit, onRun: onControls });
    if (onAdvancedFind) items.push({ label: "상세 찾기 · 바꾸기", keywords: "find replace 찾기 바꾸기", disabled: busy || !canEdit, onRun: onAdvancedFind });
    if (onConversion && !copyRestricted) {
      items.push({ label: "접근성 검사", keywords: "accessibility 접근성 검사", disabled: busy, onRun: () => onConversion("review") });
      items.push({ label: "HTML 내보내기", keywords: "html export 변환 내보내기", disabled: busy || !canEdit, onRun: () => onConversion("export") });
    }
    if (properties) items.push({ label: "문서 속성 · 정보", keywords: "properties info 문서 속성 정보", disabled: busy, onRun: () => setShowProperties(true) });
    return items;
  }, [
    onSave, canSave, onPrint, onDownload, saving, onSubmitApproval, canEdit, loading,
    onXlsxTable, filterTools, onSortDetails, autoFillTools, onPasteSpecial, onNumberDetails, onSheetAlignment, onSheetBorders, onStyles, engineKey, onInputSettings, onCalculation, onDefinedNames, onMathFunctions, busy, onToc, onMath, onLanguage, onProtection, onHeaders, onSections,
    onPageLayout, onLineNumbers, onNotes, onIndex, onReferences, onRevisions, onComments,
    onFloatingShape, onMailMerge, onControls, onAdvancedFind, onConversion, copyRestricted, properties,
  ]);

  const quickSearchMatches = useMemo(() => {
    if (!term) return [];
    return quickCommands.filter(
      (item) => item.label.toLowerCase().includes(term) || item.keywords.toLowerCase().includes(term),
    );
  }, [quickCommands, term]);

  const searchResults = searchRibbon([...allActions,["실행 취소","undo",null],["다시 실행","redo",null]],term);
  const ribbonRoot=useRef<HTMLDivElement>(null);
  useRibbonHints(ribbonRoot);
  const latestRequest=useRef(0);
  useEffect(()=>{
    setFailure("");
    setQuery("");
    return ()=>{latestRequest.current++;};
  },[commandAdapter]);
  const reasonFor=([,id,args,viewOnly]:RibbonAction)=>
    disabledReason(commandAdapter?.getCommandState(id,args),busy,canEdit || !!viewOnly);

  const activeLayoutTab = layoutTabs?.find((t) => t.key === activeTab) ?? null;

  const run = async (label: string, id: string, args: unknown = null) => {
    const root=ribbonRoot.current;
    if(!root?.isConnected || root.closest('[hidden],[inert],[aria-hidden="true"]')) return;
    const request=++latestRequest.current;
    const allowed=canEdit || allActions.some(([,key,payload,view])=>view && key===id && payload===args);
    const reason=disabledReason(commandAdapter?.getCommandState(id,args),busy,allowed);
    setFailure(reason);
    if(reason || !commandAdapter) return;
    try {
      const result=commandAdapter.executeWithFeedback
        ? await commandAdapter.executeWithFeedback(id,args)
        : {ok:await commandAdapter.execute(id,args)};
      if(request===latestRequest.current && !result.ok) setFailure(result.reason || label+" 명령을 실행할 수 없습니다.");
    } catch {
      if(request===latestRequest.current) setFailure(label+" 명령을 실행할 수 없습니다.");
    }
  };

  const selectTab = (tab: string) => {
    latestRequest.current++;
    setQuery("");
    setFailure("");
    setActiveTab(tab);
  };

  const renderActionButton = (action: RibbonAction, variant: "compact" | "large" | "style-card") => {
    const [label, id, args, viewOnly] = action;
    const state = commandAdapter?.getCommandState(id, args);
    const reason=disabledReason(state,busy,canEdit || !!viewOnly);
    const disabled=!!reason;
    const active = Boolean(state?.active);
    const visual = getActionVisual(label, id);

    if (variant === "style-card") {
      const previewClass =
        label === "제목 1"
          ? "text-[13px] font-bold text-[#1b3c73]"
          : label === "제목 2"
          ? "text-[12px] font-bold text-[#21579a]"
          : label === "제목 3"
          ? "text-[11px] font-semibold text-slate-700"
          : "text-[11px] font-normal text-slate-800";
      return (
        <button
          key={label}
          type="button"
          disabled={disabled}
          aria-pressed={active}
          title={reason ? label+' · '+reason : label}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => void run(label, id, args)}
          className="px-2.5 py-1 rounded-[4px] border border-slate-200 bg-white hover:border-[#1b3c73]/60 hover:bg-[#f0f4fa] aria-pressed:border-[#1b3c73] aria-pressed:bg-[#e5edf9] disabled:opacity-40 disabled:cursor-not-allowed flex flex-col items-center justify-center min-w-[56px] h-[44px] transition-colors cursor-pointer"
        >
          <span className={`leading-tight ${previewClass}`}>가나다</span>
          <span className="text-[9px] text-slate-500 mt-0.5 leading-none">{label}</span>
        </button>
      );
    }

    if (variant === "large") {
      return (
        <button
          key={label}
          type="button"
          disabled={disabled}
          aria-pressed={active}
          title={reason ? label+' · '+reason : label}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => void run(label, id, args)}
          className="px-2 py-1 rounded-[4px] border border-transparent hover:border-[#1b3c73]/30 hover:bg-[#f0f4fa] hover:text-[#1b3c73] aria-pressed:bg-[#e5edf9] aria-pressed:border-[#1b3c73] aria-pressed:text-[#1b3c73] text-slate-700 disabled:opacity-40 disabled:cursor-not-allowed flex flex-col items-center justify-center gap-0.5 min-w-[48px] h-[44px] transition-colors cursor-pointer"
        >
          <span className="text-[#1b3c73]">{visual.icon ?? <FileText className="w-4 h-4" />}</span>
          <span className="text-[10px] font-medium leading-tight whitespace-nowrap">{label}</span>
        </button>
      );
    }

    // Compact icon + optional label button
    const showLabel = !!term || !visual.iconOnly;
    return (
      <button
        key={label}
        type="button"
        disabled={disabled}
        aria-pressed={active}
        title={reason ? label+' · '+reason : label}
        aria-label={label}
        aria-description={reason || undefined}
        data-command={id}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => void run(label, id, args)}
        className={`shrink-0 text-[11px] font-medium rounded-[3px] ${
          showLabel ? "px-1.5 py-0.5" : "p-1"
        } text-slate-700 bg-white border border-slate-200/80 hover:border-[#1b3c73]/40 hover:bg-[#f0f4fa] hover:text-[#1b3c73] aria-pressed:bg-[#e5edf9] aria-pressed:border-[#1b3c73] aria-pressed:text-[#1b3c73] disabled:opacity-40 disabled:cursor-not-allowed inline-flex items-center gap-1 transition-colors cursor-pointer`}
      >
        {visual.icon}
        {visual.swatch && (
          <span
            className="w-2.5 h-2.5 rounded-[2px] border border-slate-300 shrink-0"
            style={{ backgroundColor: visual.swatch }}
          />
        )}
        {showLabel && <span className="whitespace-nowrap">{label}</span>}
      </button>
    );
  };

  const renderLayoutGroup = (grp: RibbonLayoutGroup) => {
    if (engineKey === "betteroffice-pptx" && grp.gallery === "shapes" && commandAdapter) {
      return <RibbonSection key="shapes" label={grp.title}>
        <ShapeGallery actions={allActions} adapter={commandAdapter} locked={busy || !canEdit} run={run} />
      </RibbonSection>;
    }
    const resolved = grp.actionLabels
      .map((lbl) => actionLookup.get(lbl))
      .filter((a): a is RibbonAction => Boolean(a));
    if (resolved.length === 0) return null;

    const variant =
      grp.layout === "style-gallery"
        ? "style-card"
        : grp.layout === "large-buttons"
        ? "large"
        : "compact";

    return (
      <RibbonSection key={grp.title} label={grp.title}>
        <div
          className={
            variant === "compact"
              ? "flex flex-wrap items-center gap-1 max-w-[320px]"
              : "flex items-center gap-1"
          }
        >
          {resolved.map((action) => renderActionButton(action, variant))}
        </div>
      </RibbonSection>
    );
  };

  const ribbonPanel = !term && activeLayoutTab && activeLayoutTab.key !== "home" &&
    engineKey === "betteroffice-docx" && commandAdapter ? (
    <DocxRibbon onAccessibility={onConversion&&!copyRestricted?()=>onConversion("review"):undefined} onLanguage={onLanguage} onMath={onMath} onProtection={onProtection} onMailMerge={onMailMerge} onControls={onControls} onComments={onComments} onRevisions={onRevisions} onNotes={onNotes} onIndex={onIndex} onToc={onToc} onAutoField={onAutoField} onInfoField={onInfoField} onReferences={onReferences} onArrange={onArrange} onFloatingShape={onFloatingShape} onEffects={onEffects} onFormat={onFormat} onAnchor={onAnchor} onWrap={onWrap} onTableData={commandAdapter.canExecute("tableAction","selectTable")?onTableData:undefined} onStructure={onStructure} onTableStyle={commandAdapter.canExecute("tableAction","selectTable")?onTableStyle:undefined} onBorders={commandAdapter.canExecute("tableAction","selectTable")?onBorders:undefined} onCellSize={commandAdapter.canExecute("tableAction","selectTable")?onCellSize:undefined} onFloatTable={onFloatTable} onSections={onSections} onHeaders={onHeaders} onLineNumbers={onLineNumbers} onPageLayout={onPageLayout} onDirection={onDirection} key={activeLayoutTab.key} tab={activeLayoutTab.key} adapter={commandAdapter}
      actions={allActions} locked={busy || !canEdit} busy={busy} run={run} />
  ) : !term && activeLayoutTab && activeLayoutTab.key !== "home" &&
    engineKey === "betteroffice-xlsx" && commandAdapter ? (
    <XlsxRibbon onXlsxTable={onXlsxTable} filterTools={filterTools} onSortDetails={onSortDetails} onCalculation={onCalculation} onDefinedNames={onDefinedNames} onMathFunctions={onMathFunctions} key={activeLayoutTab.key} tab={activeLayoutTab.key} adapter={commandAdapter}
      actions={allActions} locked={busy || !canEdit} busy={busy} run={run} />
  ) : !term && activeLayoutTab && activeLayoutTab.key !== "home" &&
    engineKey === "betteroffice-pptx" && commandAdapter ? (
    <PptxRibbon key={activeLayoutTab.key} tab={activeLayoutTab.key} adapter={commandAdapter}
      actions={allActions} locked={busy || !canEdit} busy={busy} run={run} />
  ) : !term && activeLayoutTab?.key === "home" && engineKey && commandAdapter ? (
    <HomeRibbon sheetSizes={sheetSizes} onAdvancedFind={onAdvancedFind} key={engineKey} engine={engineKey} adapter={commandAdapter} actions={allActions}
      locked={busy || !canEdit} busy={busy} run={run} extras={extraControls} underlineMenu={underlineMenu} onScriptFonts={onScriptFonts} onSpacing={onSpacing} onLists={onLists} autoFillTools={autoFillTools} onPasteSpecial={onPasteSpecial} onNumberDetails={onNumberDetails} onSheetAlignment={onSheetAlignment} onSheetBorders={onSheetBorders} onStyles={onStyles} />
  ) : (
    <div className="hb-home">
      {term ? (
        <RibbonSection label={`"${query.trim()}" 검색 결과`}>
          <div className="flex items-center gap-1">
            {quickSearchMatches.slice(0, 6).map((item) => (
              <button
                key={"quick:" + item.label}
                type="button"
                disabled={item.disabled}
                onMouseDown={(event) => event.preventDefault()}
                onClick={() => {
                  setQuery("");
                  item.onRun();
                }}
                className="shrink-0 text-[11px] font-semibold rounded-[4px] px-2 py-0.5 text-[#1b3c73] bg-[#edf4ff] border border-[#bfd5f8] hover:bg-[#dce9ff] disabled:opacity-40 disabled:cursor-not-allowed inline-flex items-center gap-1 transition-colors cursor-pointer"
              >
                <Sparkles className="w-3 h-3 shrink-0" />
                <span className="whitespace-nowrap">{item.label}</span>
              </button>
            ))}
            {searchResults.map((action) => renderActionButton(action, "compact"))}
            {!failure && quickSearchMatches.length === 0 && searchResults.length===1 && reasonFor(searchResults[0]) && (
              <span role="status" className="text-xs text-slate-700">{reasonFor(searchResults[0])}</span>
            )}
            {quickSearchMatches.length === 0 && searchResults.length === 0 && (
              <span className="text-xs text-slate-500 px-1">일치하는 명령이 없습니다.</span>
            )}
          </div>
        </RibbonSection>
      ) : activeTab === "file" ? (
        <div className="flex items-center gap-1">
          <RibbonSection label="문서 작업">
            <div className="flex items-center gap-1">
              {versions && <RibbonButton icon={<FileText className="w-3.5 h-3.5" />} label="버전" disabled={busy} onClick={versions.compare} />}
              {recovery && <RibbonButton icon={<FileText className="w-3.5 h-3.5" />} label="복구" disabled={busy} onClick={() => setShowRecovery(true)} />}
              {onInputSettings && <RibbonButton icon={<Settings2 size={14}/>} label="환경" disabled={busy || !canEdit} onClick={onInputSettings} />}
              {properties && <RibbonButton icon={<FileText className="w-3.5 h-3.5" />} label="정보" disabled={busy} onClick={() => setShowProperties(true)} />}
              {onCreateNew && (
                <RibbonButton icon={<FilePlus2 className="w-3.5 h-3.5" />} label="새 문서" onClick={onCreateNew} />
              )}
              <RibbonButton
                icon={<Save className="w-3.5 h-3.5" />}
                label={saving ? "저장 중..." : "저장"}
                primary
                disabled={!canSave}
                onClick={onSave}
              />
              {onPrint && (
                <RibbonButton
                  icon={<Printer className="w-3.5 h-3.5" />}
                  label="인쇄·PDF"
                  disabled={loading}
                  onClick={onPrint}
                />
              )}
            </div>
          </RibbonSection>

          {onConversion&&<RibbonSection label="변환">
            <div className="flex items-center gap-1">
              <RibbonButton command="docx.691" icon={<FileText size={14}/>} label="열기·가져오기"
                disabled={busy||!canEdit||copyRestricted} onClick={()=>onConversion("import")}/>
              <RibbonButton command="docx.697" icon={<Download size={14}/>} label="HTML 내보내기"
                disabled={busy||!canEdit||copyRestricted} onClick={()=>onConversion("export")}/>
            </div>
          </RibbonSection>}
          <RibbonSection label="내보내기 · 관리">
            <div className="flex items-center gap-1">
              {onRename && (
                <RibbonButton
                  icon={<Pencil className="w-3.5 h-3.5" />}
                  label="이름 변경"
                  disabled={!canEdit || loading}
                  onClick={onRename}
                />
              )}
              {onCopy && canEdit && (
                <RibbonButton icon={<Download className="w-3.5 h-3.5" />} label="편집본 저장" disabled={busy} onClick={onCopy} />
              )}
              {onDownload && (
                <RibbonButton icon={<Download className="w-3.5 h-3.5" />} label="원본 다운로드" disabled={saving} onClick={onDownload} />
              )}
              {downloadUrl && (
                <a
                  href={downloadUrl}
                  className="px-2 py-0.5 h-[26px] rounded-[4px] border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1"
                >
                  <Download className="w-3.5 h-3.5" />
                  원본 다운로드
                </a>
              )}
              {onSwitchOnlyOffice && (
                <RibbonButton
                  icon={<ExternalLink className="w-3.5 h-3.5" />}
                  label="ONLYOFFICE 전환"
                  onClick={onSwitchOnlyOffice}
                />
              )}
              {onSubmitApproval && (
                <RibbonButton
                  icon={<Send className="w-3.5 h-3.5" />}
                  label="전자결재 상신"
                  disabled={!canEdit || loading}
                  onClick={onSubmitApproval}
                />
              )}
              {onDelete && (
                <RibbonButton
                  icon={<Trash2 className="w-3.5 h-3.5" />}
                  label="문서 삭제"
                  danger
                  disabled={!canEdit || loading}
                  onClick={onDelete}
                />
              )}
            </div>
          </RibbonSection>
        </div>
      ) : activeLayoutTab ? (
        <div className="flex items-center gap-1">
          {activeLayoutTab.groups.map((grp) => renderLayoutGroup(grp))}
        </div>
      ) : activeTab === "review" ? (
        <RibbonSection label="검토·서식">
          <div className="flex items-center gap-1">
            <RibbonButton
              icon={<FileCheck2 className="w-3.5 h-3.5" />}
              label="원본 서식 검증"
              disabled={!onVerify || loading}
              title={onVerify ? "직렬화 및 재로드 서식 보존 검증" : "현재 엔진에서 미지원"}
              onClick={onVerify}
            />
            <RibbonButton
              icon={<Printer className="w-3.5 h-3.5" />}
              label="PDF / 인쇄"
              disabled={!onPrint || loading}
              title={onPrint ? "인쇄용 PDF 미리보기" : "현재 엔진에서 미지원"}
              onClick={onPrint}
            />
            {onSwitchOnlyOffice && (
              <RibbonButton
                icon={<ExternalLink className="w-3.5 h-3.5" />}
                label="ONLYOFFICE 전환"
                onClick={onSwitchOnlyOffice}
              />
            )}
          </div>
        </RibbonSection>
      ) : (
        /* Non-BetterOffice engines (HWP / HTML / MD / PDF) fallback Home tab */
        <div className="flex items-center gap-1">
          <RibbonSection label="문서">
            <div className="flex items-center gap-1">
              <RibbonButton
                icon={<Save className="w-3.5 h-3.5" />}
                label={saving ? "저장 중..." : "저장"}
                primary
                disabled={!canSave}
                title={canSave ? "문서 저장 (Ctrl+S)" : "편집 권한이 없거나 준비 중"}
                onClick={onSave}
              />
              {onPrint && (
                <RibbonButton
                  icon={<Printer className="w-3.5 h-3.5" />}
                  label="인쇄·PDF"
                  disabled={loading}
                  title="인쇄 / PDF (Ctrl+P)"
                  onClick={onPrint}
                />
              )}
            </div>
          </RibbonSection>
          <RibbonSection label="편집">
            <div className="flex items-center gap-1">
              <RibbonButton
                icon={<Undo2 className="w-3.5 h-3.5" />}
                label="실행 취소"
                disabled={!canUndo}
                onClick={() => void run("실행 취소", "undo")}
              />
              <RibbonButton
                icon={<Redo2 className="w-3.5 h-3.5" />}
                label="다시 실행"
                disabled={!canRedo}
                onClick={() => void run("다시 실행", "redo")}
              />
            </div>
          </RibbonSection>
          {onApplyFields && (
            <RibbonSection label="자동화">
              <RibbonButton
                icon={<Sparkles className="w-3.5 h-3.5" />}
                label="누름틀 자동 입력"
                disabled={!canEdit || loading}
                onClick={onApplyFields}
              />
            </RibbonSection>
          )}
          {extraControls && (
            <RibbonSection label="도구">
              <div className="flex items-center gap-1">{extraControls}</div>
            </RibbonSection>
          )}
        </div>
      )}
    </div>
  );

  const statusIndicator =
    failure && statusTone !== "error" ? (
      <span role="alert" className="text-[11px] text-amber-700 font-medium">
        {failure}
      </span>
    ) : (
      <div role={statusTone==="error"?"alert":"status"} aria-atomic="true" data-office-status={statusTone} className="text-[11px] text-slate-600 flex items-center gap-1.5 min-w-0">
        {statusTone === "working" ? (
          <Loader2 className="w-3 h-3 animate-spin text-[#1b3c73] shrink-0" />
        ) : statusTone === "error" ? (
          <ShieldAlert className="w-3 h-3 text-rose-600 shrink-0" />
        ) : (
          <CheckCircle2 className="w-3 h-3 text-emerald-600 shrink-0" />
        )}
        <span className={`truncate max-w-[160px] ${statusTone === "error" ? "text-rose-700 font-medium" : ""}`}>
          {statusMessage}
        </span>
      </div>
    );

  return (
    <div ref={ribbonRoot} className="select-none shrink-0 bg-[#f9fbfd]" data-header-collapsed={headerCollapsed ? "true" : "false"}>
      {versions?.snapshot && <VersionComparison port={versions} snapshot={versions.snapshot} />}
      {showRecovery && recovery && <DraftRecovery key={recovery.scope} port={recovery} close={() => setShowRecovery(false)} />}
      {showProperties && properties && <DocumentProperties port={properties} canEdit={canEdit} close={() => setShowProperties(false)} />}
      {/* 1단: Google Docs 스타일 초슬림 메뉴 바 (헤더 접기 시 숨김) */}
      {!headerCollapsed && (
        <div data-ribbon-header className="bg-[#f9fbfd] border-b border-[#e8edf5] px-2.5 min-h-[30px] flex-wrap md:flex-nowrap flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 min-w-0 max-md:w-full">
            {/* 문서 배지 및 제목 */}
            <div className="flex items-center gap-1.5 pr-1.5 border-r border-[#dce3ee] shrink-0">
              <span className={`px-1.5 py-0.5 rounded-[3px] text-white text-[10px] font-bold tracking-wide leading-none shrink-0 ${badgeColorClass}`}>
                {docTypeBadge}
              </span>
              <h2 className="font-semibold text-slate-800 text-[12px] truncate max-w-[150px]" title={title}>
                {title}
              </h2>
              <span className="text-[10px] text-slate-400 shrink-0">v{version}</span>
            </div>

            {/* 메뉴 탭 (파일 · 홈 · 삽입 · 디자인 · 레이아웃 · 검토 · 보기) */}
            <div role="group" aria-label="리본 탭" className="flex overflow-x-auto items-center gap-0.5"
              onKeyDown={event=>{
                if(event.nativeEvent.isComposing || event.ctrlKey || event.altKey || event.metaKey) return;
                const keys=["ArrowLeft","ArrowRight","Home","End"];
                if(!keys.includes(event.key)) return;
                event.preventDefault();
                event.stopPropagation();
                const buttons=Array.from(event.currentTarget.querySelectorAll("button"));
                const index=buttons.indexOf(event.target as HTMLButtonElement);
                const next=event.key==="Home"?0:event.key==="End"?buttons.length-1:
                  (index+(event.key==="ArrowRight"?1:-1)+buttons.length)%buttons.length;
                buttons[next]?.focus();
              }}>
              {tabs.map((t) => {
                const active = !term && activeTab === t.key;
                const contextual = t.key === "table" || t.key === "picture";
                return (
                  <button
                    key={t.key}
                    type="button"
                    aria-pressed={active}
                    tabIndex={t.key === activeTab || (!tabs.some(tab => tab.key === activeTab) && t.key === "home") ? 0 : -1}
                    onMouseDown={(event) => event.preventDefault()}
                    onClick={() => selectTab(t.key)}
                    className={`px-2.5 py-0.5 text-[12px] rounded-t-[5px] border-b-2 transition-colors cursor-pointer whitespace-nowrap leading-5 ${
                      active
                        ? "border-[#1b3c73] bg-[#e8f0fe]/90 text-[#1b3c73] font-semibold"
                        : contextual
                        ? "border-amber-400 bg-amber-50 text-amber-900 font-semibold hover:bg-amber-100"
                        : "border-transparent bg-transparent text-slate-700 font-medium hover:bg-[#e8eef7] hover:text-[#1b3c73]"
                    }`}
                  >
                    {t.label}
                  </button>
                );
              })}
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {engineKey && (
              <div className="relative flex items-center">
                <Search className="w-3 h-3 text-slate-400 absolute left-2 pointer-events-none" />
                <input
                  type="search"
                  aria-label="편집 명령 검색"
                  placeholder="어떤 작업을 원하시나요?"
                  value={query}
                  onChange={(event) => {
                    latestRequest.current++;
                    setQuery(event.target.value);
                    setFailure("");
                  }}
                  onKeyDown={(event) => {
                    if (composing(event.nativeEvent)) return;
                    if (event.key==="Escape") {
                      event.preventDefault();
                      latestRequest.current++;
                      setQuery("");
                      setFailure("");
                    } else if(event.key==="Enter" && !event.repeat) {
                      if (quickSearchMatches.length === 1 && searchResults.length === 0 && !quickSearchMatches[0].disabled) {
                        event.preventDefault();
                        const target = quickSearchMatches[0];
                        setQuery("");
                        target.onRun();
                      } else if (searchResults.length===1 && quickSearchMatches.length === 0) {
                        event.preventDefault();
                        const [label,id,args]=searchResults[0];
                        void run(label,id,args);
                      }
                    }
                  }}
                  className="w-44 focus:w-60 h-[24px] rounded-full border border-[#d7e2f1] bg-[#edf2fa] text-slate-800 placeholder:text-slate-500 pl-6 pr-2.5 text-[11px] focus:bg-white focus:border-[#1b3c73]/50 focus:shadow-xs focus:outline-none transition-all"
                />
              </div>
            )}

            {statusIndicator}

            {!compact && (
              <button
                disabled={saving}
                onClick={() => {
                  if (!unsaved || window.confirm("저장하지 않은 변경 사항을 버리고 문서를 닫을까요?")) onClose();
                }}
                className="p-1 rounded text-slate-500 hover:bg-[#e8eef7] hover:text-slate-800 cursor-pointer"
                aria-label="문서 닫기"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>
      )}

      {/* 2단: Google Docs 스타일 단일 행 필(Pill) 툴바 — 상단 메뉴 접힘 시에도 항상 유지 */}
      <div className="hb-pill-wrap">
        <div className="hb-pill-bar">
          {/* 좌측 고정 빠른 실행 (저장 · 실행 취소 · 다시 실행 · 인쇄 · 다운로드) */}
          <div className="flex items-center gap-0.5 shrink-0">
            <button
              type="button"
              disabled={!canSave}
              onMouseDown={(event) => event.preventDefault()}
              onClick={onSave}
              title={unsaved ? "변경 사항 저장 필요 (Ctrl+S)" : "저장 (Ctrl+S)"}
              aria-label="빠른 저장"
              className={`hb-key ${unsaved && canSave ? "hb-save-dirty" : ""}`}
            >
              <Save className="w-3.5 h-3.5" />
              {unsaved && canSave && <span className="text-[11px] font-semibold">저장</span>}
            </button>
            <button
              type="button"
              disabled={!canUndo}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => void run("실행 취소", "undo")}
              title="실행 취소 (Ctrl+Z)"
              aria-label="빠른 실행 취소"
              className="hb-key"
            >
              <Undo2 className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={!canRedo}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => void run("다시 실행", "redo")}
              title="다시 실행 (Ctrl+Y)"
              aria-label="빠른 다시 실행"
              className="hb-key"
            >
              <Redo2 className="w-3.5 h-3.5" />
            </button>
            {onPrint && (
              <button
                type="button"
                disabled={busy}
                onMouseDown={(event) => event.preventDefault()}
                onClick={onPrint}
                title="인쇄 / PDF (Ctrl+P)"
                aria-label="빠른 인쇄"
                className="hb-key"
              >
                <Printer className="w-3.5 h-3.5" />
              </button>
            )}
            {onDownload && (
              <button
                type="button"
                disabled={saving}
                onMouseDown={(event) => event.preventDefault()}
                onClick={onDownload}
                title="원본 다운로드"
                aria-label="빠른 원본 다운로드"
                className="hb-key hb-hide-narrow"
              >
                <Download className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <span className="hb-pill-divider" aria-hidden="true" />

          {/* 중앙 단일 행 탭 도구 영역 */}
          {ribbonPanel}

          <span className="hb-pill-divider" aria-hidden="true" />

          {/* 우측 고정 헤더/메뉴 접기·펼치기 (Google Docs 스타일 ^ / v) */}
          <button
            type="button"
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => setHeaderCollapsed((v) => !v)}
            className="hb-key shrink-0"
            title={headerCollapsed ? "메뉴 표시" : "메뉴 숨기기"}
            aria-label={headerCollapsed ? "메뉴 표시" : "메뉴 숨기기"}
            aria-expanded={!headerCollapsed}
          >
            {headerCollapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
          </button>
        </div>
      </div>

      <div className="sr-only">{engineLabel}</div>
    </div>
  );
}

/**
 * 단일 행 필 툴바용 섹션 구분자 (그룹명은 aria-label로 접근성 유지).
 */
function RibbonSection({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <section className="hb-group" aria-label={label}>
      <div className="hb-tools">{children}</div>
    </section>
  );
}

export function OfficeStatusBar({
  sync,
  engineLabel,
  version,
  canEdit,
  storageLabel = "로컬 저장소",
  extraText,
  onZoom,
}: {
  sync?: CollaborationStatusProps;
  engineLabel: string;
  version: number;
  canEdit: boolean;
  storageLabel?: string;
  extraText?: string;
  onZoom?: (scale: number) => void;
}) {
  const [activeZoom, setActiveZoom] = useState(1);
  return (
    <div className="px-3 py-1 bg-[#f3f5f8] border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600 shrink-0">
      <div className="flex items-center gap-3">
        <span className="font-semibold text-[#1b3c73]">{engineLabel}</span>
        <span>버전 v{version}</span>
        <span className={canEdit ? "text-slate-700" : "text-amber-700 font-medium"}>
          {canEdit ? "편집 모드" : "읽기 전용"}
        </span>
      </div>
      <div className="flex items-center gap-3">
        {extraText && <span>{extraText}</span>}
        {onZoom && (
          <div className="inline-flex items-center gap-0.5 rounded border border-slate-200 bg-white px-1 py-0.5">
            {[0.75, 1, 1.25, 1.5].map((scale) => (
              <button
                key={scale}
                type="button"
                aria-pressed={activeZoom === scale}
                onClick={() => {
                  setActiveZoom(scale);
                  onZoom(scale);
                }}
                className={`px-1.5 py-0.5 rounded text-[10px] font-medium cursor-pointer transition-colors ${
                  activeZoom === scale
                    ? "bg-[#e8f0fe] text-[#1b3c73] font-semibold"
                    : "hover:bg-[#f0f4fa] hover:text-[#1b3c73] text-slate-600"
                }`}
                title={`화면 배율 ${Math.round(scale * 100)}%`}
              >
                {Math.round(scale * 100)}%
              </button>
            ))}
          </div>
        )}
        <span className="text-emerald-700 font-medium">{storageLabel}</span>
      </div>
      {sync && <CollaborationStatus key={sync.documentId + ":" + sync.version} {...sync} />}
    </div>
  );
}

function RibbonButton({
  command,
  icon,
  label,
  primary = false,
  danger = false,
  disabled = false,
  title,
  onClick,
}: {
  command?: string;
  icon: React.ReactNode;
  label: string;
  primary?: boolean;
  danger?: boolean;
  disabled?: boolean;
  title?: string;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      data-command={command}
      disabled={disabled || !onClick}
      title={title}
      onMouseDown={(event) => event.preventDefault()}
      onClick={onClick}
      className={`px-2 h-[26px] rounded-[4px] text-[12px] font-medium inline-flex items-center gap-1 whitespace-nowrap transition-colors ${
        primary
          ? "bg-[#1b3c73] hover:bg-[#142d57] text-white disabled:opacity-40"
          : danger
          ? "border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 disabled:opacity-40"
          : "border border-[#cfd9e8] bg-white hover:bg-[#dce7fb] hover:border-[#1b3c73]/40 hover:text-[#1b3c73] text-slate-700 disabled:opacity-40"
      } ${disabled || !onClick ? "cursor-not-allowed" : "cursor-pointer"}`}
    >
      {icon}
      {label}
    </button>
  );
}
