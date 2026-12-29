import "./styles/office.css";

// 공통 계약 인터페이스 (contracts/v1 사본)
export type { HostContext, OfficeFilePort } from "./contracts/ports";

export { createOfficeSession, type OfficeSessionController, type SessionState, type SessionEnd } from "./adapters/office/session";
export type { OfficeSession } from "./serverAccess";

// 오피스 타입
export type {
  DepartmentMembershipInfo,
  DocumentSubmissionItem,
  DocumentTemplateItem,
  JsonSchemaProperty,
  OfficeDocType,
  OfficeDocumentDetail,
  OfficeDocumentItem,
  OfficeDocumentRevision,
  OnlyOfficeConfigResponse,
  TemplateSchemaJson,
  TemplateVersionItem,
} from "./types/office";

// 어댑터 & 명령 계층
export type { OfficeAdapter, OfficeCapabilities } from "./adapters/office/types";
export {
  createBetterOfficeCommandAdapter,
  type ChurchOfficeCommandAdapter,
  type CommandAdapterCapabilities,
  type CommandState,
  type EditorSelectionSnapshot,
} from "./adapters/office/commandAdapter";
export {
  officeCommands,
  type CommandGroup,
  type RibbonAction,
} from "./adapters/office/ribbonCommands";
export { RhwpOfficeAdapter, type RhwpMountOptions } from "./adapters/office/rhwpAdapter";
export {
  OfficeStorage,
  createStorageFromPort,
  useOfficeStorage,
  type OfficeStorageAdapter,
  type OfficeTemplatesPort,
  type OfficeWorkspacePort,
} from "./adapters/office/storage";
export {
  bindingKindLabel,
  bindingPlaceholderForDocType,
  buildBoundOfficeBinary,
  prepareTemplateBindings,
  type BuildBoundParams,
  defaultBindingKindForDocType,
  formatBoundValue,
  resolveFieldBindings,
  type TemplateBindingKind,
  type TemplateFieldBindingSpec,
} from "./adapters/office/templateBinder";
export {
  OfficeHttpError,
  createHostOfficeAdapter,
  createHostOfficeFilePort,
  type HostHttpAdapterOptions,
} from "./adapters/office/hostHttpAdapter";

// UI 컴포넌트 (각 무거운 편집기는 소비자 또는 HanabokOfficeWorkspace에서 lazy 로딩 권장)
export { OfficeRibbon, OfficeStatusBar, type OfficeRibbonProps } from "./components/OfficeRibbon";
export { useOfficeFile } from "./components/useOfficeFile";
export {
  HanabokOfficeWorkspace,
  type HanabokOfficeWorkspaceProps,
} from "./components/HanabokOfficeWorkspace";
export {
  HtmlMarkdownEditorPanel,
  type HtmlMarkdownEditorPanelProps,
} from "./components/HtmlMarkdownEditorPanel";
export {
  TemplatesWorkspace,
  type TemplatesWorkspaceProps,
} from "./components/TemplatesWorkspace";
export { DocxEditorPanel, SpreadsheetPanel, PptxEditorPanel } from "./components/LazyOfficePanels";
export type { DocxEditorPanelProps } from "./components/DocxEditorPanel";
export type { SpreadsheetPanelProps } from "./components/SpreadsheetPanel";
export type { PptxEditorPanelProps } from "./components/PptxEditorPanel";
export { default as HwpEditorPanel, type HwpEditorPanelProps } from "./components/HwpEditorPanel";
export { default as PdfPreviewPanel, type PdfPreviewPanelProps } from "./components/PdfPreviewPanel";
export { default as OnlyOfficePanel, type OnlyOfficePanelProps } from "./components/OnlyOfficePanel";

export type { ApprovalCopy, ApprovalRecord, OfficeApprovalPort } from "./adapters/office/approval";

export { applyCommandGroup, searchRibbon } from "./adapters/office/commandRouting";

export * from "./adapters/office/concurrentEdits";
export * from "./adapters/office/collaboration";
