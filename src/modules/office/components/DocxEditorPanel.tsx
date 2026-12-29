import {DocxLineDialog} from "./DocxLineDialog";
import {lineSource,type LineSource} from "../adapters/office/docxLinesXml";
import {lineFrames,type Frames} from "../adapters/office/docxLinePrint";
import {DocxPageDialog} from "./DocxPageDialog";
import {pageSource,type PageSource} from "../adapters/office/docxPageXml";
import {DocxTabsDialog} from "./DocxTabsDialog";
import {tabSource,type TabSource} from "../adapters/office/docxTabsXml";
import {DocxSpacingDialog} from "./DocxSpacingDialog";
import {spacingSource,type SpacingSource} from "../adapters/office/docxSpacingXml";
import {DocxListDialog} from "./DocxListDialog";
import {readLists,type ListSource} from "../adapters/office/docxListXml";
import {DocxStylePane} from "./DocxStylePane";
import {readStyleModel} from "../adapters/office/docxStyleModel";
import {TypographyDialog} from "./TypographyDialog";
import {ScriptFontDialog} from "./ScriptFontDialog";
import {scriptFontSource} from "../adapters/office/scriptFontCopy";
import {underlineRange} from "../adapters/office/docxUnderline";
import { DocxUnderline } from "./DocxUnderline";
import { DocxDirectionDialog } from "./DocxDirectionDialog";
import { directionDocument, type DirectionDocument } from "../adapters/office/docxDirection";
import { useEngineLifecycle } from "./useEngineLifecycle";
import { downloadName } from "../adapters/office/inputSafety.js";
import { useOfficeFile } from "./useOfficeFile";
import { updateDocxItalicPreview } from "./docxItalicPreview";
import ko from "@betteroffice/docx-i18n/ko";
import { createDocxIme, type DocxStoryField } from "../adapters/office/docxIme";
import { applyStoryFields, readStoryFields } from "../adapters/office/docxStories";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { DocxEditor, type BundledFontProvider, type DocxEditorRef } from "@betteroffice/docx-react";
import { createKimjungchulMeasurementProvider } from "../adapters/office/kimjungchulFontProvider";
import "@betteroffice/docx-react/styles.css";
import { BarChart3, Loader2, Table2 } from "lucide-react";
import { useOfficeStorage } from "../adapters/office/storage";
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
  canEdit,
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
    savedVersion,
    write,
    editorRoot, reportError,
  } = useOfficeFile(doc, "DOCX", canEdit, serialize, onUpdated, {
    composing,
    prepareEdit: stories.fields.length ? data => applyStoryFields(data,stories.changes) : undefined,
    onPrint: () => void commands?.execute("print", null),
    onFind: () => void commands?.execute("find", null),
    onReplace: () => {
      if (canEdit) void commands?.execute("replace", null);
    },
  });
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

  return (
    <section ref={editorRoot} data-office-editor={doc.id}
      className={
        fullScreen
          ? "bg-white flex flex-col flex-1 min-h-0 h-full w-full overflow-hidden"
          : "bg-white rounded-2xl border-2 border-blue-200 overflow-hidden shadow-sm flex flex-col h-[calc(100vh-140px)] min-h-[640px]"
      }
    >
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
      {lines && canEdit && <DocxLineDialog {...lines} title={doc.title} close={()=>{
        setLines(null);
        requestAnimationFrame(()=>editorApiRef.current?.focus());
      }} save={bytes=>{setLines(null); void write("copy",bytes);}} />}
      <OfficeRibbon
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
        onPrint={() => void commands?.execute("print", null)}
        onSubmitApproval={onSubmitApproval}
        onSwitchOnlyOffice={onlyOfficeReady ? onSwitchOnlyOffice : undefined}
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
                        onClick={() => void handleExportMarkdown()}
                        className="flex-1 px-2 py-1 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 font-medium text-[11px]"
                      >
                        MD 내보내기
                      </button>
                      <button
                        type="button"
                        onClick={() => void handleExportText()}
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

      {loading || !docBytes ? (
        <div className="flex-1 min-h-0 p-12 text-center text-sm text-slate-500 flex items-center justify-center gap-2">
          {loading && <Loader2 className="w-4 h-4 animate-spin" />}
          {message}
        </div>
      ) : (
        <div ref={canvasRoot}
          onKeyDownCapture={handleBodyKey}
          onPointerDownCapture={invalidateCaret}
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
        extraText={autoSaveEnabled ? "자동 저장 활성 · Ctrl+S 저장" : "수동 저장 · Ctrl+S 저장"}
        onZoom={(scale) => {
          void commands?.execute("zoom", { scale });
          refreshPreview();
        }}
      />
    </section>
  );
}
