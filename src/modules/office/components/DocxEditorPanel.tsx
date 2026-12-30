import type {Conversion} from "./DocxConversionPane";
import {reviewDocument} from "../adapters/office/docxConversionXml";
import {findSource,type FindSource} from "../adapters/office/docxFindXml";
import {languageSource,type LanguageSource} from "../adapters/office/docxLanguageXml";
import type {Preferences} from "../adapters/office/docxLanguage";
import {pageMap} from "../adapters/office/docxPageFlowXml";
import {printSource,type PrintSource} from "../adapters/office/docxPrintXml";
import {mathSource,type MathSource} from "../adapters/office/docxMathXml";
import {protectionState,protectionSource,type ProtectionSource} from "../adapters/office/docxProtectionXml";
import {permissions,protectionLabel} from "../adapters/office/docxProtection";
import {mailSource,type MailSource} from "../adapters/office/docxMailXml";
import {controlSource,type ControlSource} from "../adapters/office/docxControlsXml";
import {commentSource,type CommentSource} from "../adapters/office/docxCommentsXml";
import {commentPdf} from "../adapters/office/docxCommentPrint";
import {revisionSource,type RevisionSource} from "../adapters/office/docxRevisionsXml";
import {noteSource,type NoteSource} from "../adapters/office/docxNotesXml";
import {indexSource,type IndexSource} from "../adapters/office/docxIndexXml";
import {tocSource,type TocSource} from "../adapters/office/docxTocXml";
import {autoFieldSource,type AutoFieldSource} from "../adapters/office/docxAutoFieldXml";
import type {AutoKind} from "../adapters/office/docxAutoFields";
import {infoFieldSource,type InfoFieldSource} from "../adapters/office/docxInfoFieldXml";
import type {Kind as InfoKind} from "../adapters/office/docxInfoFields";
import {referenceSource,type ReferenceSource} from "../adapters/office/docxReferenceXml";
import {shapeSource,type ShapeSource} from "../adapters/office/docxFloatingShapeXml";
import {pictureSource,type PictureSource,type PictureHit} from "../adapters/office/docxPictureWrapXml";
import type {Mode as WrapMode} from "../adapters/office/docxPictureWrap";
import {tableDataSource,type TableDataSource} from "../adapters/office/docxTableDataXml";
import {structureSource} from "../adapters/office/docxStructureXml";
import type {Action as StructureAction} from "../adapters/office/docxStructure";
import {tableStyleSource,type TableStyleSource} from "../adapters/office/docxTableStyleXml";
import {borderSource,type BorderSource} from "../adapters/office/docxBorderXml";
import type {Side} from "../adapters/office/docxBorders";
import {floatSource,type FloatSource} from "../adapters/office/docxFloatXml";
import {cellSizeSource,type CellSizeSource} from "../adapters/office/docxCellXml";
import {headerSource,type HeaderSource} from "../adapters/office/docxHeaderXml";
import {sectionSource,type SectionSource} from "../adapters/office/docxSectionXml";
import {lineSource,type LineSource} from "../adapters/office/docxLinesXml";
import {lineFrames,type Frames} from "../adapters/office/docxLinePrint";
import {pageSource,type PageSource} from "../adapters/office/docxPageXml";
import {tabSource,type TabSource} from "../adapters/office/docxTabsXml";
import {spacingSource,type SpacingSource} from "../adapters/office/docxSpacingXml";
import {readLists,type ListSource} from "../adapters/office/docxListXml";
import {readStyleModel} from "../adapters/office/docxStyleModel";
import {scriptFontSource} from "../adapters/office/scriptFontCopy";
import {underlineRange} from "../adapters/office/docxUnderline";
import { DocxUnderline } from "./DocxUnderline";
import { directionDocument, type DirectionDocument } from "../adapters/office/docxDirection";
import { useEngineLifecycle } from "./useEngineLifecycle";
import { downloadName } from "../adapters/office/inputSafety.js";
import { downloadOfficeFile,useOfficeFile } from "./useOfficeFile";
import { updateDocxItalicPreview } from "./docxItalicPreview";
import ko from "@betteroffice/docx-i18n/ko";
import { createDocxIme, type DocxStoryField } from "../adapters/office/docxIme";
import { applyStoryFields, readStoryFields } from "../adapters/office/docxStories";
import { lazy, Suspense, useCallback, useContext, useEffect, useMemo, useRef, useState } from "react";

const DocxConversionPane = lazy(() => import("./DocxConversionPane").then((m) => ({ default: m.DocxConversionPane })));
const DocxFindPane = lazy(() => import("./DocxFindPane").then((m) => ({ default: m.DocxFindPane })));
const DocxLanguagePane = lazy(() => import("./DocxLanguagePane").then((m) => ({ default: m.DocxLanguagePane })));
const DocxPrintDialog = lazy(() => import("./DocxPrintDialog").then((m) => ({ default: m.DocxPrintDialog })));
const DocxMathGallery = lazy(() => import("./DocxMathGallery").then((m) => ({ default: m.DocxMathGallery })));
const DocxProtectionDialog = lazy(() => import("./DocxProtectionDialog").then((m) => ({ default: m.DocxProtectionDialog })));
const DocxMailPane = lazy(() => import("./DocxMailPane").then((m) => ({ default: m.DocxMailPane })));
const DocxControlPane = lazy(() => import("./DocxControlPane").then((m) => ({ default: m.DocxControlPane })));
const DocxCommentPane = lazy(() => import("./DocxCommentPane").then((m) => ({ default: m.DocxCommentPane })));
const DocxRevisionPane = lazy(() => import("./DocxRevisionPane").then((m) => ({ default: m.DocxRevisionPane })));
const DocxNotesDialog = lazy(() => import("./DocxNotesDialog").then((m) => ({ default: m.DocxNotesDialog })));
const DocxIndexDialog = lazy(() => import("./DocxIndexDialog").then((m) => ({ default: m.DocxIndexDialog })));
const DocxTocDialog = lazy(() => import("./DocxTocDialog").then((m) => ({ default: m.DocxTocDialog })));
const DocxAutoFieldDialog = lazy(() => import("./DocxAutoFieldDialog").then((m) => ({ default: m.DocxAutoFieldDialog })));
const DocxInfoFieldDialog = lazy(() => import("./DocxInfoFieldDialog").then((m) => ({ default: m.DocxInfoFieldDialog })));
const DocxReferenceDialog = lazy(() => import("./DocxReferenceDialog").then((m) => ({ default: m.DocxReferenceDialog })));
const DocxShapeArrangeDialog = lazy(() => import("./DocxShapeArrangeDialog").then((m) => ({ default: m.DocxShapeArrangeDialog })));
const DocxShapeGallery = lazy(() => import("./DocxShapeGallery").then((m) => ({ default: m.DocxShapeGallery })));
const DocxPictureEffectsGallery = lazy(() => import("./DocxPictureEffectsGallery").then((m) => ({ default: m.DocxPictureEffectsGallery })));
const DocxPictureFormatPane = lazy(() => import("./DocxPictureFormatPane").then((m) => ({ default: m.DocxPictureFormatPane })));
const DocxPictureAnchorDialog = lazy(() => import("./DocxPictureAnchorDialog").then((m) => ({ default: m.DocxPictureAnchorDialog })));
const DocxPictureWrapDialog = lazy(() => import("./DocxPictureWrapDialog").then((m) => ({ default: m.DocxPictureWrapDialog })));
const DocxTableDataDialog = lazy(() => import("./DocxTableDataDialog").then((m) => ({ default: m.DocxTableDataDialog })));
const DocxStructureDialog = lazy(() => import("./DocxStructureDialog").then((m) => ({ default: m.DocxStructureDialog })));
const DocxTableStyleDialog = lazy(() => import("./DocxTableStyleDialog").then((m) => ({ default: m.DocxTableStyleDialog })));
const DocxBorderDialog = lazy(() => import("./DocxBorderDialog").then((m) => ({ default: m.DocxBorderDialog })));
const DocxCellSizeDialog = lazy(() => import("./DocxCellSizeDialog").then((m) => ({ default: m.DocxCellSizeDialog })));
const DocxFloatTableDialog = lazy(() => import("./DocxFloatTableDialog").then((m) => ({ default: m.DocxFloatTableDialog })));
const DocxHeaderDialog = lazy(() => import("./DocxHeaderDialog").then((m) => ({ default: m.DocxHeaderDialog })));
const DocxSectionDialog = lazy(() => import("./DocxSectionDialog").then((m) => ({ default: m.DocxSectionDialog })));
const DocxLineDialog = lazy(() => import("./DocxLineDialog").then((m) => ({ default: m.DocxLineDialog })));
const DocxPageDialog = lazy(() => import("./DocxPageDialog").then((m) => ({ default: m.DocxPageDialog })));
const DocxTabsDialog = lazy(() => import("./DocxTabsDialog").then((m) => ({ default: m.DocxTabsDialog })));
const DocxSpacingDialog = lazy(() => import("./DocxSpacingDialog").then((m) => ({ default: m.DocxSpacingDialog })));
const DocxListDialog = lazy(() => import("./DocxListDialog").then((m) => ({ default: m.DocxListDialog })));
const DocxStylePane = lazy(() => import("./DocxStylePane").then((m) => ({ default: m.DocxStylePane })));
const TypographyDialog = lazy(() => import("./TypographyDialog").then((m) => ({ default: m.TypographyDialog })));
const ScriptFontDialog = lazy(() => import("./ScriptFontDialog").then((m) => ({ default: m.ScriptFontDialog })));
const DocxDirectionDialog = lazy(() => import("./DocxDirectionDialog").then((m) => ({ default: m.DocxDirectionDialog })));
import { DocxEditor, type BundledFontProvider, type DocxEditorRef } from "@betteroffice/docx-react";
import { createKimjungchulMeasurementProvider } from "../adapters/office/kimjungchulFontProvider";
import "@betteroffice/docx-react/styles.css";
import { BarChart3, Loader2, Table2 } from "lucide-react";
import { OfficeCacheScope, useOfficeStorage } from "../adapters/office/storage";
import {
  auditDocxStructure,
  computeDocxTextStats,
  docxDeletionRange,
  exportDocxToMarkdown,
  exportDocxToPlainText,
  extractDocxHeadings,
  type DocxHeadingItem,
  type DocxStructureAudit,
  type DocxTextStats,
} from "../adapters/office/docxStats";
import {
  createBetterOfficeCommandAdapter,
  type ChurchOfficeCommandAdapter,
} from "../adapters/office/commandAdapter";
import { OfficeRibbon, OfficeStatusBar } from "./OfficeRibbon";
import { BiblicalLanguagePopover } from "./BiblicalLanguagePopover";
import type { OfficeDocumentItem } from "../types/office";

export interface DocxEditorPanelProps {
  document: OfficeDocumentItem;
  canEdit: boolean;
  fullScreen?: boolean;
  onUpdated: (updated: OfficeDocumentItem) => void;
  onSubmitApproval?: () => void;
  onSwitchOnlyOffice?: () => void;
  onCreateNew?: () => void;
  onRename?: () => void;
  onDelete?: () => void;
  onClose: () => void;
}

const HANABOK_DOCX_FONTS = [
  { name: "KimjungchulGothic", fontFamily: '"KimjungchulGothic", "김정철고딕", sans-serif', category: "sans-serif" as const },
  { name: "KimjungchulMyungjo", fontFamily: '"KimjungchulMyungjo", "김정철명조", serif', category: "serif" as const },
  { name: "KimjungchulScript", fontFamily: '"KimjungchulScript", "김정철손글씨", cursive', category: "other" as const },
  { name: "Arial", fontFamily: "Arial, sans-serif", category: "sans-serif" as const },
  { name: "Calibri", fontFamily: "Calibri, sans-serif", category: "sans-serif" as const },
  { name: "Times New Roman", fontFamily: '"Times New Roman", serif', category: "serif" as const },
  { name: "Georgia", fontFamily: "Georgia, serif", category: "serif" as const },
  { name: "Courier New", fontFamily: '"Courier New", monospace', category: "monospace" as const },
];

/**
 * BetterOffice Rust/WASM DOCX 공식 React 에디터 (@betteroffice/docx-react@0.6.1, Apache-2.0).
 * 빈 신규 문서는 docx(MIT)로 유효한 초기 OOXML을 자동 생성해 즉시 편집할 수 있다.
 */
export default function DocxEditorPanel({
  document: doc,
  canEdit:hostCanEdit,
  fullScreen = false,
  onUpdated,
  onSubmitApproval,
  onSwitchOnlyOffice,
  onCreateNew,
  onRename,
  onDelete,
  onClose,
}: DocxEditorPanelProps) {
  const editorApiRef = useRef<DocxEditorRef | null>(null);
  const canvasRoot = useRef<HTMLDivElement>(null);
  const previewRafRef = useRef<number | null>(null);
  const previewTimerRef = useRef<number | null>(null);
  const refreshPreview = useCallback(() => {
    if (previewRafRef.current !== null) cancelAnimationFrame(previewRafRef.current);
    if (previewTimerRef.current !== null) window.clearTimeout(previewTimerRef.current);
    previewRafRef.current = requestAnimationFrame(() => {
      previewRafRef.current = null;
      if (canvasRoot.current) updateDocxItalicPreview(canvasRoot.current);
    });
    // OffscreenCanvas worker paint can commit slightly after DOM mirror updates.
    previewTimerRef.current = window.setTimeout(() => {
      previewTimerRef.current = null;
      if (canvasRoot.current) updateDocxItalicPreview(canvasRoot.current);
    }, 90);
  }, []);
  useEffect(() => {
    const onResize = () => refreshPreview();
    window.addEventListener("resize", onResize);
    return () => {
      window.removeEventListener("resize", onResize);
      if (previewRafRef.current !== null) cancelAnimationFrame(previewRafRef.current);
      if (previewTimerRef.current !== null) window.clearTimeout(previewTimerRef.current);
    };
  }, [refreshPreview]);
  const workspaceApi = useOfficeStorage();
  const [commands, setCommands] = useState<ChurchOfficeCommandAdapter | null>(null);

  const [docBytes, setDocBytes] = useState<Uint8Array | null>(null);
  const protection=useMemo(()=>docBytes?protectionState(docBytes):null,[docBytes]);
  const guarded=!!protection?.active;
  const canEdit=hostCanEdit&&!guarded;
  const canComment=canEdit||!!protection&&permissions(protection,hostCanEdit).comment;
  const [dialog,setDialog]=useState<ProtectionSource|null>(null);
  useEffect(()=>setDialog(null),[docBytes,hostCanEdit]);
  const [fontProvider, setFontProvider] = useState<BundledFontProvider | undefined>(undefined);
  const [loading, setLoading] = useState(true);
  const [onlyOfficeReady, setOnlyOfficeReady] = useState(false);

  // DOCX-02: 가변 표 삽입(행×열) 팝오버
  const [tablePopoverOpen, setTablePopoverOpen] = useState(false);
  const [tableRows, setTableRows] = useState(3);
  const [tableCols, setTableCols] = useState(4);
  // DOCX-246/247/166/147: 문서 통계, 제목 개요 및 구조 감사 팝오버
  const [statsOpen, setStatsOpen] = useState(false);
  const [docStats, setDocStats] = useState<DocxTextStats | null>(null);
  const [docHeadings, setDocHeadings] = useState<DocxHeadingItem[]>([]);
  const [docAudit, setDocAudit] = useState<DocxStructureAudit | null>(null);

  const ime = useMemo(() => createDocxIme<EventTarget>(), [docBytes,canEdit]);
  const [composing,setComposing] = useState(false);
  const stories = useMemo(() => ({
    fields: docBytes ? readStoryFields(docBytes) : [],
    changes: new Map<DocxStoryField,string>(),
  }), [docBytes]);
  useEffect(() => { setComposing(false); }, [ime]);

  function startComposition(target: EventTarget) {
    if (!canEdit) return;
    invalidateCaret();
    ime.start(target);
    setComposing(true);
  }

  function finishComposition(target: EventTarget) {
    if (ime.finish(target)) {
      setComposing(false);
      refreshPreview();
    }
  }

  function changeStory(field: DocxStoryField, value: string) {
    if (!canEdit || (stories.changes.get(field) ?? field.text) === value) return;
    if (value === field.text) stories.changes.delete(field);
    else stories.changes.set(field,value);
    markDirty();
  }

  // The worker exposes caret context asynchronously. Serialize repeated deletes and
  // discard late responses after a focus, pointer, composition or input change.
  const deleteQueue = useRef(Promise.resolve());
  const inputGeneration = useRef(0);
  const invalidateCaret = () => { inputGeneration.current++; };

  function handleBodyKey(event: React.KeyboardEvent) {
    if (ime.active() && (event.key.startsWith("Arrow") || event.key === "Backspace" || event.key === "Delete")) {
      // Let the platform IME consume candidate navigation without moving the document caret.
      // A raw delete (unlike an IME Process key) would edit the backing textarea
      // without notifying the editor of compositionend.
      if (event.nativeEvent.isComposing && event.keyCode !== 229 &&
          (event.key === "Backspace" || event.key === "Delete")) event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (!event.isTrusted) return;
    const api = editorApiRef.current;
    const target = event.target;
    const key = event.key;
    if (!canEdit || !api || !(target instanceof HTMLTextAreaElement) ||
        (key !== "Backspace" && key !== "Delete") || event.defaultPrevented ||
        ime.active() || event.nativeEvent.isComposing || event.keyCode === 229 || event.ctrlKey ||
        event.metaKey || event.altKey || event.shiftKey) {
      invalidateCaret();
      return;
    }
    const generation = inputGeneration.current;
    const current = () => generation === inputGeneration.current && editorApiRef.current === api &&
      target.isConnected && target.ownerDocument.activeElement === target;
    const press = (name: string, shiftKey = false) => target.dispatchEvent(
      new KeyboardEvent("keydown", {key:name, code:name, shiftKey, bubbles:true, cancelable:true}),
    );
    event.preventDefault();
    event.stopPropagation();
    deleteQueue.current = deleteQueue.current.then(async () => {
      if (!current()) return;
      const info = await api.readSelectionInfo();
      if (!current()) return;
      if (info && !info.selectedText) {
        const text = info.before + info.after;
        const caret = info.before.length;
        const backward = key === "Backspace";
        const range = docxDeletionRange(text, caret, caret, backward);
        if (range) {
          // Bound synthetic key events for pathological combining-mark sequences.
          if (range.to - range.from > 256) {
            setMessage("결합 문자가 너무 깁니다. 범위를 선택한 뒤 삭제하세요.");
            return;
          }
          const left = Array.from(text.slice(range.from, caret)).length;
          const right = Array.from(text.slice(caret, range.to)).length;
          // Move out of a partially traversed cluster before selecting the whole glyph.
          for (let i = 0; i < (backward ? right : left); i++)
            press(backward ? "ArrowRight" : "ArrowLeft");
          for (let i = 0; i < left + right; i++)
            press(backward ? "ArrowLeft" : "ArrowRight", true);
        }
      }
      press(key);
    }).catch(() => { if (current()) setMessage("문자 위치를 확인하지 못했습니다. 다시 시도하세요."); });
  }

  const [sections,setSections]=useState<SectionSource|null>(null);
  useEffect(()=>setSections(null),[docBytes,canEdit]);
  const [cellSize,setCellSize]=useState<CellSizeSource|null>(null);
  useEffect(()=>setCellSize(null),[docBytes,canEdit]);
  // When a floating table overlaps a preceding paragraph the worker may
  // place its caret in the paragraph. Keep placement reachable from the
  // table text that was hit, without enabling structural edits on the body.
  const [tableHit,setTableHit]=useState<string|null>(null);
  useEffect(()=>setTableHit(null),[docBytes,canEdit]);
  const [conversion,setConversion]=useState<Conversion|null>(null);
  useEffect(()=>setConversion(null),[docBytes,canEdit,guarded]);
  async function showConversion(mode:Conversion["mode"]) {
    const api=editorApiRef.current;
    if (!api||!docBytes||guarded||saving||(!canEdit&&mode!=="review")) return;
    if (mode==="import") {setConversion({mode});return;}
    try {
      const bytes=dirty||savedVersion.current!==null?await serialize():docBytes;
      if (bytes&&api===editorApiRef.current) setConversion({mode,...reviewDocument(new Uint8Array(bytes))});
    } catch (err) {reportError(err);}
  }
  const [find,setFind]=useState<FindSource|null>(null);
  useEffect(()=>setFind(null),[docBytes,canEdit]);
  const [language,setLanguage]=useState<LanguageSource|null>(null);
  const languageScope=useContext(OfficeCacheScope)||workspaceApi.recoveryScope;
  const localLanguage=useRef<Preferences|null>(null);
  useEffect(()=>{setLanguage(null);},[docBytes,canEdit,languageScope]);
  const [math,setMath]=useState<MathSource|null>(null);
  useEffect(()=>setMath(null),[docBytes,canEdit]);
  const [mail,setMail]=useState<MailSource|null>(null);
  useEffect(()=>setMail(null),[docBytes,canEdit]);
  const [controls,setControls]=useState<ControlSource|null>(null);
  useEffect(()=>setControls(null),[docBytes,canEdit]);
  const [comments,setComments]=useState<CommentSource|null>(null);
  useEffect(()=>setComments(null),[docBytes,canComment]);
  const [revisions,setRevisions]=useState<RevisionSource|null>(null);
  useEffect(()=>setRevisions(null),[docBytes,canEdit]);
  async function openReview(kind:"find"|"language"|"math"|"protection"|"revisions"|"comments"|"controls"|"mail") {
    const api=editorApiRef.current;
    if (!api||!docBytes||saving) return;
    try {
      // Keep the original markup, including revision types the editor cannot generate.
      const selection=!guarded&&(kind==="comments"||kind==="controls"||kind==="find"||kind==="language"||kind==="math")?await api.readSelectionInfo():null;
      if (api!==editorApiRef.current) return;
      const live=!guarded&&(dirty||savedVersion.current!==null);
      const model=live||kind==="controls"||kind==="mail"||kind==="find"||kind==="language"||kind==="math"?await properties.load():null;
      const bytes=live?await serialize():docBytes;
      if (!bytes||api!==editorApiRef.current||!canvasRoot.current) return;
      if (kind==="find") {
        if (model&&canEdit) {
          const data=new Uint8Array(bytes);
          // Preview pending header edits. The shared copy path will write them exactly once.
          setFind(findSource(data,model,selection,stories.changes.size?applyStoryFields(data,stories.changes):undefined));
        }
        return;
      }
      if (kind==="language") {
        if (model&&canEdit) setLanguage(languageSource(new Uint8Array(bytes),model,selection));
        return;
      }
      if (kind==="math") {
        if (model&&canEdit) setMath(mathSource(new Uint8Array(bytes),model,selection?.paraId??null,live?docBytes:undefined));
        return;
      }
      if (kind==="protection") {
        setDialog(protectionSource(new Uint8Array(bytes),hostCanEdit,model?.coreXml));
        return;
      }
      if (kind==="mail") {
        if (model&&canEdit) setMail(mailSource(new Uint8Array(bytes),model));
        return;
      }
      if (kind==="controls") {
        if (model&&canEdit) setControls(controlSource(new Uint8Array(bytes),model,selection?.paraId??null));
        return;
      }
      if (kind==="comments") setComments(commentSource(new Uint8Array(bytes),canComment,selection,model?.coreXml,live?docBytes:undefined));
      else setRevisions(revisionSource(new Uint8Array(bytes),canvasRoot.current,canEdit,model?.coreXml));
    } catch(error) {reportError(error);}
  }
  const [notes,setNotes]=useState<NoteSource|null>(null);
  useEffect(()=>setNotes(null),[docBytes,canEdit]);
  const [indexData,setIndexData]=useState<IndexSource|null>(null);
  useEffect(()=>setIndexData(null),[docBytes,canEdit]);
  const [toc,setToc]=useState<TocSource|null>(null);
  useEffect(()=>setToc(null),[docBytes,canEdit]);
  const [autoField,setAutoField]=useState<{source:AutoFieldSource;kind:AutoKind}|null>(null);
  useEffect(()=>setAutoField(null),[docBytes,canEdit]);
  const [infoField,setInfoField]=useState<{source:InfoFieldSource;kind:InfoKind}|null>(null);
  useEffect(()=>setInfoField(null),[docBytes,canEdit]);
  async function openField(request:{info:InfoKind}|{auto:AutoKind}|{toc:true}|{index:true}|{notes:true}) {
    const api=editorApiRef.current;
    if (!api||!canEdit||saving) return;
    try {
      const info=await api.readSelectionInfo();
      if (api!==editorApiRef.current) return;
      const model=await properties.load();
      if (api!==editorApiRef.current) return;
      const bytes=await serialize();
      if (!bytes||api!==editorApiRef.current||!canvasRoot.current) return;
      const data=new Uint8Array(bytes);
      if ("notes" in request) setNotes(noteSource(data,model,canvasRoot.current));
      else if ("index" in request) setIndexData(indexSource(data,model,canvasRoot.current,info?.paraId??null));
      else if ("toc" in request) setToc(tocSource(data,model,canvasRoot.current,info?.paraId??null));
      else if ("auto" in request) setAutoField({source:autoFieldSource(data,model,info??null),kind:request.auto});
      else {
        const map=await pageMap(api);
        if (api!==editorApiRef.current||!canvasRoot.current) return;
        setInfoField({source:infoFieldSource(data,model,doc.title,info?.paraId??null,canvasRoot.current,api.getTotalPages(),map),kind:request.info});
      }
    } catch(error) {reportError(error);}
  }
  const [references,setReferences]=useState<ReferenceSource|null>(null);
  useEffect(()=>setReferences(null),[docBytes,canEdit]);
  async function openReferences() {
    const api=editorApiRef.current;
    if (!api||!canEdit||saving) return;
    try {
      const info=await api.readSelectionInfo();
      if (api!==editorApiRef.current) return;
      const bytes=await serialize();
      if (bytes&&api===editorApiRef.current&&canvasRoot.current)
        setReferences(referenceSource(new Uint8Array(bytes),info?.paraId??null,canvasRoot.current,api.getTotalPages()));
    } catch(error) {reportError(error);}
  }
  const [shapes,setShapes]=useState<ShapeSource|null>(null);
  useEffect(()=>setShapes(null),[docBytes,canEdit]);
  const [arranging,setArranging]=useState(false);
  async function openShapes(arrange=false) {
    const api=editorApiRef.current;
    if (!api||!canEdit||saving) return;
    try {
      const info=await api.readSelectionInfo();
      if (api!==editorApiRef.current) return;
      const bytes=await serialize();
      if (bytes&&api===editorApiRef.current) {
        setShapes(shapeSource(new Uint8Array(bytes),info?.paraId??null,docBytes));
        setArranging(arrange);
      }
    } catch(error) {reportError(error);}
  }
  const [pictureHit,setPictureHit]=useState<PictureHit|null>(null);
  const [picture,setPicture]=useState<{source:PictureSource;panel:"wrap"|"anchor"|"format"|"insert"|"effects";mode?:WrapMode}|null>(null);
  useEffect(()=>{setPictureHit(null);setPicture(null);},[docBytes,canEdit]);
  async function openPicture(mode?:WrapMode,panel:"wrap"|"anchor"|"format"|"insert"|"effects"="wrap") {
    const api=editorApiRef.current;
    if (!api||!canEdit||saving) return;
    try {
      const hit=pictureHit;
      const info=await api.readSelectionInfo();
      if (api!==editorApiRef.current) return;
      const bytes=await serialize();
      if (bytes&&api===editorApiRef.current) setPicture({source:pictureSource(new Uint8Array(bytes),hit,info?.paraId??null,panel==="format"||panel==="insert"),panel,mode});
    } catch(error) {reportError(error);}
  }
  function documentPointer(event:React.PointerEvent<HTMLDivElement>) {
    invalidateCaret();
    setPictureHit(null);
    setTableHit(null);
    if (!canEdit || event.button!==0) return;
    const page=(event.target as Element).closest(".canvas-page");
    if (!page) return;
    // The worker paints into a canvas. Match the accessible image mirror
    // instead of using a media ID which can be shared by several drawings.
    let hit:PictureHit|null=null;
    for (const image of page.querySelectorAll(".layout-run-image")) {
      const box=image.getBoundingClientRect();
      if (event.clientX<box.left||event.clientX>box.right||event.clientY<box.top||event.clientY>box.bottom) continue;
      if (hit) {hit={ambiguous:true};break;}
      hit={label:image.getAttribute("aria-label")??"",paragraph:image.closest(".layout-paragraph")?.getAttribute("data-block-id")??null};
    }
    setPictureHit(hit);
    const runs=page.querySelectorAll(".layout-page-content > .layout-table .layout-run-text");
    for (const run of runs) {
      const box=run.getBoundingClientRect();
      if (event.clientX<box.left||event.clientX>box.right||event.clientY<box.top||event.clientY>box.bottom) continue;
      setTableHit(run.closest(".layout-paragraph")?.textContent??"");
      break;
    }
  }
  const [borders,setBorders]=useState<{source:BorderSource;side:Side}|null>(null);
  useEffect(()=>setBorders(null),[docBytes,canEdit]);
  const [tableStyle,setTableStyle]=useState<TableStyleSource|null>(null);
  useEffect(()=>setTableStyle(null),[docBytes,canEdit]);
  const [structure,setStructure]=useState<{source:ReturnType<typeof structureSource>;action:StructureAction}|null>(null);
  useEffect(()=>setStructure(null),[docBytes,canEdit]);
  const [tableData,setTableData]=useState<TableDataSource|null>(null);
  useEffect(()=>setTableData(null),[docBytes,canEdit]);
  async function openTableSettings(mode:"size"|"placement"|"border"|"style"|"structure"|"data",side:Side="top",action:StructureAction="range") {
    const api=editorApiRef.current;
    const inTable=commands?.canExecute("tableAction","selectTable");
    if (!api || !canEdit || saving || (!inTable&&action!=="from"&&(mode!=="placement"||tableHit===null))) return;
    try {
      await api.flushPendingInput();
      const selection=inTable||action==="from"?await api.readSelectionInfo():{paraId:null,paragraphText:tableHit??""};
      if (api!==editorApiRef.current) return;
      const bytes=await serialize();
      if (!bytes || api!==editorApiRef.current) return;
      if (mode==="size") setCellSize(cellSizeSource(new Uint8Array(bytes),selection));
      else if (mode==="border") setBorders({source:borderSource(new Uint8Array(bytes),selection),side});
      else if (mode==="style") setTableStyle(tableStyleSource(new Uint8Array(bytes),selection));
      else if (mode==="structure") setStructure({source:structureSource(new Uint8Array(bytes),selection),action});
      else if (mode==="data") setTableData(tableDataSource(new Uint8Array(bytes),selection));
      else setFloatTable(floatSource(new Uint8Array(bytes),selection));
    } catch (error) { reportError(error); }
  }
  const [floatTable,setFloatTable]=useState<FloatSource|null>(null);
  useEffect(()=>setFloatTable(null),[docBytes,canEdit]);
  const [headers,setHeaders]=useState<HeaderSource|null>(null);
  useEffect(()=>setHeaders(null),[docBytes,canEdit]);
  const [lines,setLines]=useState<{source:LineSource;layout:Frames}|null>(null);
  useEffect(()=>setLines(null),[docBytes,canEdit]);
  const [pageSettings,setPageSettings]=useState<PageSource|null>(null);
  useEffect(()=>setPageSettings(null),[docBytes,canEdit]);
  const [tabs,setTabs]=useState<TabSource|null>(null);
  useEffect(()=>setTabs(null),[docBytes,canEdit]);
  const [paragraphSpacing,setSpacingSource]=useState<SpacingSource|null>(null);
  useEffect(()=>setSpacingSource(null),[docBytes,canEdit]);
  const [listSource,setListSource]=useState<ListSource|null>(null);
  useEffect(()=>setListSource(null),[docBytes,canEdit]);
  const [styleSource,setStyleSource]=useState<ReturnType<typeof readStyleModel> | null>(null);
  useEffect(()=>setStyleSource(null),[docBytes,canEdit]);
  const [scriptFonts,setScriptFonts] = useState<{mode:"fonts"|"typography";source:ReturnType<typeof scriptFontSource>} | null>(null);
  const FontDialog=scriptFonts?.mode==="typography"?TypographyDialog:ScriptFontDialog;
  useEffect(()=>setScriptFonts(null),[docBytes,canEdit]);
  const [direction,setDirection] = useState<DirectionDocument | null>(null);
  useEffect(()=>setDirection(null),[docBytes,canEdit]);
  // BetterOffice also emits onSave when save() is used to read a snapshot.
  const snapshotDepth = useRef(0);
  const serialize = useCallback(async () => {
    const api = editorApiRef.current;
    await api?.flushPendingInput();
    if (api !== editorApiRef.current) throw new Error("문서가 변경되었습니다.");
    snapshotDepth.current++;
    try { return await api?.save(); }
    finally { snapshotDepth.current--; }
  }, []);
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
    savedVersion,prepareCopy,
    write,
    editorRoot, reportError,
  } = useOfficeFile(doc, "DOCX", canEdit, serialize, onUpdated, {
    composing,
    prepareEdit: stories.fields.length ? data => applyStoryFields(data,stories.changes) : undefined,
    onPrint: openPrint,
    onFind: () => void commands?.execute("find", null),
    onReplace: () => {
      if (canEdit) void commands?.execute("replace", null);
    },
  });
  const [printing,setPrinting]=useState<PrintSource|null>(null);
  const openingPrint=useRef(false);
  useEffect(()=>setPrinting(null),[docBytes,guarded,hostCanEdit]);
  async function openPrint() {
    const api=editorApiRef.current;
    if (openingPrint.current||printing||!api||!docBytes) return;
    if (guarded||saving||composing) {
      reportError("문서 보호, 저장 또는 입력 상태를 확인하세요.");
      return;
    }
    openingPrint.current=true;
    try {
      await api.flushPendingInput();
      if (!commands?.canExecute("print",null)) throw Error("이 문서에서는 인쇄할 수 없습니다.");
      const current=api.getCurrentPage(),total=api.getTotalPages();
      const selection=await api.readSelectionInfo();
      const live=canEdit&&(dirty||savedVersion.current!==null);
      const data=live?await serialize():docBytes;
      if (api!==editorApiRef.current||!data) return;
      const bytes=new Uint8Array(data);
      setPrinting(printSource(stories.changes.size?applyStoryFields(bytes,stories.changes):bytes,total,current,selection,live?docBytes:undefined));
    } catch(e) {reportError(e instanceof Error?e.message:"인쇄 문서를 열 수 없습니다.");}
    finally {openingPrint.current=false;}
  }
  const engine = useEngineLifecycle(docBytes, editorApiRef, reportError, setMessage);

  useEffect(() => {
    if (savedVersion.current === doc.version) return;
    savedVersion.current = null;
    const controller = new AbortController();
    const loadDocx = async () => {
      setFailed(false);
      setDocBytes(null);
      setCommands(null);
      editorApiRef.current = null;
      setLoading(true);
      setMessage("DOCX 문서를 불러오는 중...");
      try {
        void workspaceApi
          .getOnlyOfficeConfig(doc.id)
          .then((cfg) => {
            if (!controller.signal.aborted) setOnlyOfficeReady(Boolean(cfg.configured));
          })
          .catch(() => {});

        const [{ buffer, etag }, provider] = await Promise.all([
          workspaceApi.getDocumentBytes(doc.id),
          createKimjungchulMeasurementProvider(),
        ]);
        if (!controller.signal.aborted) setFontProvider(provider);
        let bytes: Uint8Array;
        if (buffer.byteLength === 0) {
          const { Document, Packer, Paragraph, TextRun } = await import("docx");
          const blank = new Document({
            styles: {
              default: {
                document: {
                  run: {
                    font: "KimjungchulGothic",
                    size: 22,
                  },
                },
              },
            },
            sections: [
              {
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: doc.title, bold: true, size: 28, font: "KimjungchulGothic" })],
                  }),
                  new Paragraph({
                    children: [new TextRun({ text: "", font: "KimjungchulGothic" })],
                  }),
                ],
              },
            ],
          });
          const blob = await Packer.toBlob(blank);
          bytes = new Uint8Array(await blob.arrayBuffer());
        } else {
          if (controller.signal.aborted) return;
          const { validateOfficeOpen } = await import("../adapters/office/validateOfficeOpen");
          if (controller.signal.aborted) return;
          bytes = await validateOfficeOpen(buffer, "docx", controller.signal);
        }

        if (!controller.signal.aborted) {
          rememberOriginal(buffer, etag);
          setDocBytes(bytes);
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
    void loadDocx();
    return () => {
      controller.abort();
    };
  }, [doc.id, doc.version]);

  const handleInsertCustomTable = async () => {
    const r = Math.max(1, Math.min(20, Math.round(tableRows)));
    const c = Math.max(1, Math.min(12, Math.round(tableCols)));
    setTablePopoverOpen(false);
    await commands?.execute("insertTable", { rows: r, columns: c });
  };

  const handleToggleStats = async () => {
    if (statsOpen) {
      setStatsOpen(false);
      return;
    }
    setTablePopoverOpen(false);
    setStatsOpen(true);
    try {
      const bytes = await editorApiRef.current?.save();
      if (bytes) {
        const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
        const [stats, headings, audit] = await Promise.all([
          computeDocxTextStats(u8),
          extractDocxHeadings(u8),
          auditDocxStructure(u8),
        ]);
        setDocStats(stats);
        setDocHeadings(headings);
        setDocAudit(audit);
      }
    } catch {
      // ignore stats error
    }
  };

  const handleExportMarkdown = async () => {
    try {
      const bytes = await editorApiRef.current?.save();
      if (!bytes) return;
      const md = await exportDocxToMarkdown(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
      const url = URL.createObjectURL(new Blob([md], { type: "text/markdown;charset=utf-8" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = downloadName(doc.title.replace(/\.docx$/i, ""), "md");
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 15000);
      setStatsOpen(false);
      setMessage("Markdown(.md) 내보내기 완료");
    } catch (err) {
      reportError(err);
    }
  };

  const handleExportText = async () => {
    try {
      const bytes = await editorApiRef.current?.save();
      if (!bytes) return;
      const txt = await exportDocxToPlainText(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
      const url = URL.createObjectURL(new Blob([txt], { type: "text/plain;charset=utf-8" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = downloadName(doc.title.replace(/\.docx$/i, ""), "txt");
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 15000);
      setStatsOpen(false);
      setMessage("텍스트(.txt) 내보내기 완료");
    } catch (err) {
      reportError(err);
    }
  };

  function protectedCopy(bytes:Uint8Array) {
    if (hostCanEdit&&guarded) downloadOfficeFile(bytes,doc.title.replace(/\.docx$/i,"")+" (사본)","docx");
    else if (canEdit) void write("copy",bytes);
  }
  function blockCopy(e:React.SyntheticEvent) {
    if (!guarded) return;
    e.preventDefault();e.stopPropagation();
    setMessage("보호 문서의 본문 복사가 제한됩니다.");
  }
  const ShapeDialog=arranging?DocxShapeArrangeDialog:DocxShapeGallery;
  const PictureDialog=picture?.panel==="effects"?DocxPictureEffectsGallery:
    picture?.panel==="format"||picture?.panel==="insert"?DocxPictureFormatPane:
    picture?.panel==="anchor"?DocxPictureAnchorDialog:DocxPictureWrapDialog;
  return (
    <section ref={editorRoot} data-office-editor={doc.id}
      onCopyCapture={blockCopy} onCutCapture={blockCopy} onDragStartCapture={blockCopy}
      onKeyDownCapture={e=>{
        if ((e.ctrlKey||e.metaKey)&&["c","x","insert"].includes(e.key.toLowerCase())) blockCopy(e);
      }}
      className={
        fullScreen
          ? "bg-white flex flex-col flex-1 min-h-0 h-full w-full overflow-hidden"
          : "bg-white rounded-2xl border-2 border-blue-200 overflow-hidden shadow-sm flex flex-col h-[calc(100vh-140px)] min-h-[640px]"
      }
    >
      <Suspense fallback={null}>
      {printing&&!guarded&&<DocxPrintDialog source={printing} title={doc.title} close={()=>setPrinting(null)}
        render={(bytes,ready,fail)=><DocxEditor documentBuffer={bytes} readOnly mode="viewing"
          className="w-full h-full" style={{width:"100%",height:"100%"}} toolbar={null} i18n={ko}
          fontFamilies={HANABOK_DOCX_FONTS} measurementFontProvider={fontProvider} downloadOnSave={false}
          onReady={ready} onError={fail}/>}/>}
      {dialog&&<DocxProtectionDialog source={dialog} close={()=>{
        setDialog(null);requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} comments={()=>{setDialog(null);void openReview("comments");}}
        save={bytes=>{setDialog(null);protectedCopy(bytes);}}/>}
      {direction && canEdit && <DocxDirectionDialog source={direction}
        close={()=>setDirection(null)} save={bytes=>{
          setDirection(null);
          void write("copy",bytes);
        }} />}
      {scriptFonts && canEdit && <FontDialog source={scriptFonts.source} close={()=>{
          setScriptFonts(null);
          requestAnimationFrame(()=>editorApiRef.current?.focus());
        }}
        save={bytes=>{ setScriptFonts(null); void write("copy",bytes); }} />}
      {styleSource && canEdit && <DocxStylePane source={styleSource} close={()=>{
        setStyleSource(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{ setStyleSource(null); void write("copy",bytes); }} />}
      {listSource && canEdit && <DocxListDialog source={listSource} close={()=>{
        setListSource(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{ setListSource(null); void write("copy",bytes); }} />}
      {paragraphSpacing && canEdit && <DocxSpacingDialog source={paragraphSpacing} close={()=>{
        setSpacingSource(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{ setSpacingSource(null); void write("copy",bytes); }} />}
      {tabs && canEdit && <DocxTabsDialog source={tabs} close={()=>{
        setTabs(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{ setTabs(null); void write("copy",bytes); }} />}
      {pageSettings && canEdit && <DocxPageDialog source={pageSettings} close={()=>{
        setPageSettings(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setPageSettings(null); void write("copy",bytes);}} />}
      {sections && canEdit && <DocxSectionDialog source={sections} close={()=>{
        setSections(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setSections(null); void write("copy",bytes);}} />}
      {conversion&&!guarded&&(canEdit||conversion.mode==="review")&&
        <DocxConversionPane source={conversion} title={doc.title} close={()=>setConversion(null)}/>}
      {find&&canEdit&&<DocxFindPane source={find}
        close={()=>setFind(null)} save={bytes=>{setFind(null);void write("copy",bytes);}}/>}
      {language&&canEdit&&<DocxLanguagePane source={language} scope={languageScope} memory={localLanguage}
        close={()=>setLanguage(null)} save={bytes=>{setLanguage(null);void write("copy",bytes);}}/>}
      {math&&canEdit&&<DocxMathGallery source={math} close={()=>{
        setMath(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setMath(null);void write("copy",bytes);}} />}
      {mail&&canEdit&&<DocxMailPane source={mail} prepare={prepareCopy} close={()=>{
        setMail(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} />}
      {controls&&canEdit&&<DocxControlPane source={controls} close={()=>{
        setControls(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setControls(null);void write("copy",bytes);}} />}
      {comments&&<DocxCommentPane source={comments} file={doc.title} close={()=>{
        setComments(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} reveal={async id=>await editorApiRef.current?.scrollToComment(id)??false}
        print={async(items,signal)=>{
          const api=editorApiRef.current;
          if (!api||!canvasRoot.current) throw Error("편집기가 준비되지 않았습니다.");
          return commentPdf(canvasRoot.current,api.getTotalPages(),items,signal);
        }} save={bytes=>{setComments(null);if (canComment) protectedCopy(bytes);}} />}
      {revisions&&<DocxRevisionPane source={revisions} close={()=>{
        setRevisions(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} reveal={async item=>{
        const api=editorApiRef.current;
        if (!api) return false;
        if (/^\d+$/.test(item.id)&&await api.scrollToChange(Number(item.id))) return true;
        if (!item.page) return false;
        api.scrollToPage(item.page);
        return true;
      }} save={bytes=>{setRevisions(null);if (canEdit) void write("copy",bytes);}} />}
      {notes && canEdit && <DocxNotesDialog source={notes} close={()=>{
        setNotes(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setNotes(null);void write("copy",bytes);}}
        render={(bytes,page,ready,fail)=><DocxEditor documentBuffer={bytes} readOnly mode="viewing"
          className="w-full h-full" style={{width:"100%",height:"100%"}} toolbar={null} i18n={ko}
          fontFamilies={HANABOK_DOCX_FONTS} measurementFontProvider={fontProvider} downloadOnSave={false}
          onReady={api=>{
            const count=api.getTotalPages();
            ready(count);
            if (page>1&&count) api.scrollToPage(Math.min(count,page));
          }} onError={()=>fail("사본을 다시 조판할 수 없습니다.")}/>} />}
      {indexData && canEdit && <DocxIndexDialog source={indexData} close={()=>{
        setIndexData(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setIndexData(null);void write("copy",bytes);}} />}
      {toc && canEdit && <DocxTocDialog source={toc} close={()=>{
        setToc(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setToc(null);void write("copy",bytes);}} />}
      {autoField && canEdit && <DocxAutoFieldDialog {...autoField} close={()=>{
        setAutoField(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setAutoField(null);void write("copy",bytes);}} />}
      {infoField && canEdit && <DocxInfoFieldDialog {...infoField} close={()=>{
        setInfoField(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setInfoField(null);void write("copy",bytes);}} />}
      {references && canEdit && <DocxReferenceDialog source={references} close={()=>{
        setReferences(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setReferences(null);void write("copy",bytes);}} />}
      {shapes && canEdit && <ShapeDialog source={shapes} close={()=>{
        setShapes(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setShapes(null);void write("copy",bytes);}} />}
      {picture && canEdit && <PictureDialog {...picture} close={()=>{
        setPicture(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setPicture(null); void write("copy",bytes);}} />}
      {tableData && canEdit && <DocxTableDataDialog source={tableData} close={()=>{
        setTableData(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setTableData(null); void write("copy",bytes);}} />}
      {structure && canEdit && <DocxStructureDialog {...structure} close={()=>{
        setStructure(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setStructure(null); void write("copy",bytes);}} />}
      {tableStyle && canEdit && <DocxTableStyleDialog source={tableStyle} close={()=>{
        setTableStyle(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setTableStyle(null); void write("copy",bytes);}} />}
      {borders && canEdit && <DocxBorderDialog {...borders} close={()=>{
        setBorders(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setBorders(null); void write("copy",bytes);}} />}
      {cellSize && canEdit && <DocxCellSizeDialog source={cellSize} close={()=>{
        setCellSize(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setCellSize(null); void write("copy",bytes);}} />}
      {floatTable && canEdit && <DocxFloatTableDialog source={floatTable} close={()=>{
        setFloatTable(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setFloatTable(null); void write("copy",bytes);}} />}
      {headers && canEdit && <DocxHeaderDialog source={headers} close={()=>{
        setHeaders(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setHeaders(null); void write("copy",bytes);}} />}
      {lines && canEdit && <DocxLineDialog {...lines} title={doc.title} close={()=>{
        setLines(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setLines(null); void write("copy",bytes);}} />}
      </Suspense>
      <OfficeRibbon
        onSections={async ()=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const bytes=await serialize();
            if (bytes && api===editorApiRef.current) setSections(sectionSource(new Uint8Array(bytes)));
          } catch (error) { reportError(error); }
        }}
        tableHit={tableHit!==null}
        onStructure={action=>openTableSettings("structure","top",action)}
        onFloatingShape={()=>openShapes()} onArrange={()=>openShapes(true)} onReferences={openReferences} onInfoField={info=>openField({info})} onAutoField={auto=>openField({auto})} onToc={()=>openField({toc:true})} onIndex={()=>openField({index:true})} onNotes={()=>openField({notes:true})} onRevisions={()=>openReview("revisions")} onComments={()=>openReview("comments")} onMailMerge={canEdit?()=>openReview("mail"):undefined} onControls={canEdit?()=>openReview("controls"):undefined} onEffects={()=>openPicture(undefined,"effects")}
        onFormat={insert=>openPicture(undefined,insert?"insert":"format")}
        onAnchor={()=>openPicture(undefined,"anchor")} onWrap={openPicture} pictureHit={!!pictureHit}
        onTableData={()=>openTableSettings("data")}
        onTableStyle={()=>openTableSettings("style")}
        onBorders={side=>openTableSettings("border",side)}
        onCellSize={()=>openTableSettings("size")}
        onFloatTable={()=>openTableSettings("placement")}
        onHeaders={async ()=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const bytes=await serialize();
            if (bytes && api===editorApiRef.current) setHeaders(headerSource(new Uint8Array(bytes),stories.changes));
          } catch (error) { reportError(error); }
        }}
        onLineNumbers={async ()=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const bytes=await serialize();
            if (!bytes || api!==editorApiRef.current || !canvasRoot.current) return;
            const source=lineSource(new Uint8Array(bytes));
            setLines({source,layout:lineFrames(source,canvasRoot.current,api.getTotalPages())});
          } catch (error) { reportError(error); }
        }}
        onPageLayout={async ()=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const bytes=await serialize();
            if (bytes && api===editorApiRef.current) setPageSettings(pageSource(new Uint8Array(bytes)));
          } catch (error) { reportError(error); }
        }}
        onSpacing={async mode=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const range=await underlineRange(api,true).catch(()=>undefined);
            const bytes=await serialize();
            if (!bytes || api!==editorApiRef.current) return;
            const selection=range?.story==="body"?range:undefined;
            if (mode==="tabs") setTabs(tabSource(new Uint8Array(bytes),selection));
            else setSpacingSource(spacingSource(new Uint8Array(bytes),selection));
          } catch (error) { reportError(error); }
        }}
        onLists={async ()=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const range=await underlineRange(api,true).catch(()=>undefined);
            const bytes=await serialize();
            if (bytes && api===editorApiRef.current)
              setListSource(readLists(new Uint8Array(bytes),range?.story==="body"?range:undefined));
          } catch (error) { reportError(error); }
        }}
        onStyles={async ()=>{
          if (!canEdit || saving) return;
          try {
            const bytes=await serialize();
            if (bytes) setStyleSource(readStyleModel(new Uint8Array(bytes)));
          } catch (error) { reportError(error); }
        }}
        onScriptFonts={async mode=>{
          const api=editorApiRef.current;
          if (!api || !canEdit || saving) return;
          try {
            const range=await underlineRange(api,true);
            const bytes=await serialize();
            const read=await api.readParagraphs({paraIds:[range.paraId],view:"accepted"});
            if (!bytes || !read.ok || read.version!==range.version || api!==editorApiRef.current)
              throw Error("문서가 변경되었습니다. 다시 선택하세요.");
            setScriptFonts({mode,source:scriptFontSource(new Uint8Array(bytes),range)});
          } catch (error) { reportError(error); }
        }}
        underlineMenu={<DocxUnderline serialize={serialize} api={editorApiRef.current} disabled={!canEdit || saving || !commands}
          mixed={!!commands?.getCommandState("underline",null).mixed} report={reportError} copy={bytes=>void write("copy",bytes)} />}
        onDirection={async ()=>{
          if (!canEdit || saving) return;
          try {
            const bytes = await serialize();
            if (bytes) setDirection(directionDocument(new Uint8Array(bytes)));
          } catch (error) {
            reportError(error);
          }
        }}
        copyRestricted={guarded}
        onConversion={showConversion}
        onAdvancedFind={()=>openReview("find")}
        onLanguage={()=>openReview("language")}
        onMath={()=>openReview("math")}
        onProtection={()=>openReview("protection")}
        versions={versions}
        recovery={recovery}
        properties={properties}
        docTypeBadge="DOCX"
        badgeColorClass="bg-blue-600"
        title={doc.title}
        version={doc.version}
        engineLabel="BetterOffice DOCX WASM (0.6.1)"
        canEdit={canEdit}
        saving={saving}
        loading={loading || !commands}
        statusTone={failed ? "error" : loading || saving || !commands ? "working" : "ok"}
        statusMessage={message}
        commandAdapter={commands}
        onDownload={() => void write("original")}
        onCopy={() => void write("copy")}
        onSave={() => void write("save")}
        onPrint={guarded?undefined:openPrint}
        onSubmitApproval={onSubmitApproval}
        onSwitchOnlyOffice={!guarded && onlyOfficeReady ? onSwitchOnlyOffice : undefined}
        onCreateNew={onCreateNew}
        onRename={onRename}
        onDelete={onDelete}
        onClose={onClose}
        unsaved={dirty || composing}
        extraControls={
          <div className="inline-flex items-center gap-2 ml-2 relative">
            <BiblicalLanguagePopover
              disabled={!canEdit || !commands}
              onInsert={async (text) => {
                if (!commands) return false;
                try {
                  await navigator.clipboard.writeText(text);
                  return await commands.execute("pasteAsPlainText", null);
                } catch {
                  return false;
                }
              }}
            />
            <button
              type="button"
              disabled={!commands}
              onClick={() => void handleToggleStats()}
              className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40"
              title="단어 수 및 문자 수 통계 보기 (DOCX-246/247)"
            >
              <BarChart3 className="w-3.5 h-3.5" />
              글자 수
            </button>
            {statsOpen && (
              <div className="absolute left-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-lg p-3 w-56 text-xs space-y-1.5">
                <div className="flex items-center justify-between pb-1 border-b border-slate-100">
                  <span className="font-bold text-slate-800">문서 통계</span>
                  <button
                    type="button"
                    onClick={() => setStatsOpen(false)}
                    className="text-slate-400 hover:text-slate-600 text-[11px]"
                  >
                    닫기
                  </button>
                </div>
                {docStats ? (
                  <dl className="space-y-1 text-slate-700">
                    <div className="flex justify-between">
                      <dt className="text-slate-500">문단 수</dt>
                      <dd className="font-semibold">{docStats.paragraphs.toLocaleString()}</dd>
                    </div>
                    <div className="flex justify-between">
                      <dt className="text-slate-500">단어 수</dt>
                      <dd className="font-semibold">{docStats.words.toLocaleString()}</dd>
                    </div>
                    <div className="flex justify-between">
                      <dt className="text-slate-500">문자 수 (공백 포함)</dt>
                      <dd className="font-semibold">{docStats.charsWithSpaces.toLocaleString()}</dd>
                    </div>
                    <div className="flex justify-between">
                      <dt className="text-slate-500">문자 수 (공백 제외)</dt>
                      <dd className="font-semibold">{docStats.charsWithoutSpaces.toLocaleString()}</dd>
                    </div>
                    {docAudit && (
                      <div className="pt-1 border-t border-slate-100 text-[11px] text-slate-600 space-y-1">
                        <div>
                          표 {docAudit.tableCount} · 그림 {docAudit.imageCount} · 링크 {docAudit.hyperlinkCount}
                          {docAudit.bookmarkCount > 0 ? ` · 책갈피 ${docAudit.bookmarkCount}` : ""}
                          {docAudit.columnCount > 1 ? ` · ${docAudit.columnCount}단` : ""}
                          {docAudit.commentCount > 0 ? ` · 메모 ${docAudit.commentCount}` : ""}
                          {docAudit.trackedChangeCount > 0 ? ` · 변경추적 ${docAudit.trackedChangeCount}` : ""}
                          {docAudit.oMathCount > 0 ? ` · 수식 ${docAudit.oMathCount}` : ""}
                          {docAudit.contentControlCount > 0 ? ` · 양식 ${docAudit.contentControlCount}` : ""}
                          {docAudit.floatingImageCount > 0 ? ` · 부동그림 ${docAudit.floatingImageCount}` : ""}
                        </div>
                        {docAudit.missingAltTextCount > 0 && (
                          <div className="text-amber-700 bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5 text-[10px]">
                            접근성: 대체 텍스트 누락 그림 {docAudit.missingAltTextCount}건
                          </div>
                        )}
                      </div>
                    )}
                    {docHeadings.length > 0 && (
                      <div className="pt-1.5 border-t border-slate-100">
                        <div className="text-[10px] font-semibold text-slate-400 mb-1">
                          문서 개요 ({docHeadings.length})
                        </div>
                        <ul className="max-h-24 overflow-y-auto space-y-0.5 text-[11px] text-slate-600">
                          {docHeadings.map((h, i) => (
                            <li
                              key={`${h.level}-${i}`}
                              style={{ paddingLeft: `${(h.level - 1) * 8}px` }}
                              className="truncate"
                              title={h.text}
                            >
                              {h.text}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}
                    <div className="pt-2 border-t border-slate-100 flex gap-1.5">
                      <button
                        type="button"
                        disabled={guarded} onClick={() => void handleExportMarkdown()}
                        className="flex-1 px-2 py-1 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 font-medium text-[11px]"
                      >
                        MD 내보내기
                      </button>
                      <button
                        type="button"
                        disabled={guarded} onClick={() => void handleExportText()}
                        className="flex-1 px-2 py-1 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 font-medium text-[11px]"
                      >
                        TXT 내보내기
                      </button>
                    </div>
                  </dl>
                ) : (
                  <div className="text-slate-400 py-1">집계 중...</div>
                )}
              </div>
            )}
            {canEdit && (
              <>
                <button
                  type="button"
                  disabled={!commands}
                  onClick={() => {
                    setTablePopoverOpen((v) => !v);
                    setStatsOpen(false);
                  }}
                  className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40"
                  title="원하는 행·열 크기로 표 삽입"
                >
                  <Table2 className="w-3.5 h-3.5" />
                  표 삽입
                </button>
              {tablePopoverOpen && (
                <div className="absolute left-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-lg p-3 w-52 text-xs space-y-2">
                  <div className="font-semibold text-slate-800">표 크기 선택 (행 × 열)</div>
                  <div className="flex items-center gap-2">
                    <label className="flex items-center gap-1 text-slate-600">
                      행
                      <input
                        type="number"
                        min={1}
                        max={20}
                        value={tableRows}
                        onChange={(e) => setTableRows(Number(e.target.value) || 1)}
                        className="w-12 px-1.5 py-1 border border-slate-300 rounded text-center"
                      />
                    </label>
                    <span className="text-slate-400">×</span>
                    <label className="flex items-center gap-1 text-slate-600">
                      열
                      <input
                        type="number"
                        min={1}
                        max={12}
                        value={tableCols}
                        onChange={(e) => setTableCols(Number(e.target.value) || 1)}
                        className="w-12 px-1.5 py-1 border border-slate-300 rounded text-center"
                      />
                    </label>
                  </div>
                  <div className="flex justify-end gap-1.5 pt-1">
                    <button
                      type="button"
                      onClick={() => setTablePopoverOpen(false)}
                      className="px-2 py-1 rounded border border-slate-200 text-slate-600 hover:bg-slate-50"
                    >
                      취소
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleInsertCustomTable()}
                      className="px-2.5 py-1 rounded bg-[#1b3c73] text-white font-semibold hover:bg-[#142d57]"
                    >
                      삽입
                    </button>
                  </div>
                </div>
              )}
              <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer">
                <input
                  type="checkbox"
                  checked={autoSaveEnabled}
                  onChange={(e) => setAutoSaveEnabled(e.target.checked)}
                  className="rounded border-slate-300"
                />
                자동 저장
              </label>
              </>
            )}
          </div>
        }
      />

      {canEdit && !loading && stories.fields.length > 0 && (
        <details key={doc.id} className="shrink-0 border-b border-slate-200 bg-slate-50 text-xs text-slate-800">
          <summary className="cursor-pointer px-3 py-1.5 font-semibold text-blue-900">머리글·텍스트 상자 편집</summary>
          <div className="max-h-36 overflow-auto space-y-2 px-3 pb-2">
            <p>저장 후 문서를 다시 열어 이 입력란에서 변경 내용을 확인하세요.</p>
            {stories.fields.map((field,i) => (
              <label key={field.part+":"+field.index+":"+field.text} className="flex items-center gap-2">
                <span className="shrink-0">{field.box ? "텍스트 상자" : "머리글"} {i+1}</span>
                <input type="text" className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-2 py-1"
                  defaultValue={field.text}
                  onCompositionStart={e=>startComposition(e.currentTarget)}
                  onCompositionEnd={e=>{
                    finishComposition(e.currentTarget);
                    changeStory(field,e.currentTarget.value);
                  }}
                  onBlur={e=>{
                    finishComposition(e.currentTarget);
                    changeStory(field,e.currentTarget.value);
                  }}
                  onChange={e=>{ if (!ime.active()) changeStory(field,e.currentTarget.value); }}
                />
              </label>
            ))}
          </div>
        </details>
      )}

      {guarded&&protection&&<div role="status" data-command="docx.627" className="flex flex-wrap items-center gap-2 bg-amber-50 px-4 py-2 text-xs text-amber-950">
        <strong>보호 문서 · {protectionLabel(protection)}</strong>
        <span>직접 편집과 본문 복사가 제한됩니다.</span>
        <button className="font-semibold underline" disabled={saving||!commands} onClick={()=>void openReview("protection")}>보호 설정 확인</button>
      </div>}
      {loading || !docBytes ? (
        <div className="flex-1 min-h-0 p-12 text-center text-sm text-slate-500 flex items-center justify-center gap-2">
          {loading && <Loader2 className="w-4 h-4 animate-spin" />}
          {message}
        </div>
      ) : (
        <div ref={canvasRoot}
          onKeyDownCapture={e=>{setTableHit(null);setPictureHit(null);handleBodyKey(e);}}
          onPointerDownCapture={documentPointer}
          onBlurCapture={e => { invalidateCaret(); finishComposition(e.target); }}
          onCompositionStartCapture={e => startComposition(e.target)}
          onCompositionUpdateCapture={e => { if (!ime.active()) startComposition(e.target); }}
          onCompositionEndCapture={e => finishComposition(e.target)}
          onInputCapture={e => {
            invalidateCaret();
            // Chromium may cancel a composition with a final input only.
            if ((e.nativeEvent as InputEvent).isComposing === false) finishComposition(e.target);
          }}
          onPasteCapture={invalidateCaret}
          className="hanabok-office-canvas flex-1 min-h-0 w-full h-full overflow-hidden flex flex-col [&>*]:flex-1 [&>*]:min-h-0 [&>*]:w-full [&>*]:h-full">
          <DocxEditor
            key={engine.attempt}
            className="w-full h-full"
            style={{ width: "100%", height: "100%" }}
            documentBuffer={docBytes}
            fileName={`${doc.title}.docx`}
            fontFamilies={HANABOK_DOCX_FONTS}
            measurementFontProvider={fontProvider}
            showRuler={true}
            toolbar={null}
            onPrint={guarded?undefined:openPrint}
            onRenderedDomContextReady={refreshPreview}
            onFontsLoaded={refreshPreview}
            i18n={ko}
            readOnly={!canEdit}
            mode={canEdit ? "editing" : "viewing"}
            downloadOnSave={false}
            onDocumentChange={({version}) => {
              if (ime.changed(version)) markDirty();
              refreshPreview();
            }}
            onReady={(api) => {
              if (!engine.acceptReady()) return;
              editorApiRef.current = api;
              setMessage("편집기 준비 완료");
              setCommands(createBetterOfficeCommandAdapter("betteroffice-docx", api.commands));
            }}
            onSave={(buf) => { if (!snapshotDepth.current) void write("save", buf); }}
            onError={engine.onError}
          />
        </div>
      )}

      <OfficeStatusBar
        sync={{documentId:doc.id, version:doc.version, dirty, saving, failed}}
        storageLabel="워크스페이스"
        engineLabel="BetterOffice DOCX WASM (Apache-2.0)"
        version={doc.version}
        canEdit={canEdit}
        extraText={guarded?"보호 문서 · 원본 유지":autoSaveEnabled ? "자동 저장 활성 · Ctrl+S 저장" : "수동 저장 · Ctrl+S 저장"}
        onZoom={(scale) => {
          void commands?.execute("zoom", { scale });
          refreshPreview();
        }}
      />
    </section>
  );
}
