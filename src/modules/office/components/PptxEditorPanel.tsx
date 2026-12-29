import { useEngineLifecycle } from "./useEngineLifecycle";
import {PdfOutputDialog} from "./PdfOutputDialog";
import {embeddingPolicy} from "../adapters/office/pdfOutput";
import { editorShortcut } from "../adapters/office/commandRouting";
import { downloadName } from "../adapters/office/inputSafety.js";
import { useOfficeFile } from "./useOfficeFile";
import ko from "@betteroffice/pptx-i18n/ko";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { PptxEditor, type PptxAsyncEditorApi } from "@betteroffice/pptx-react";
import { loadBundledFontBytes, resolveMetricCompatFace } from "@betteroffice/fonts";
import { FileDown, ListTree, Loader2, Play, StickyNote } from "lucide-react";
import { useOfficeStorage } from "../adapters/office/storage";
import {
  auditPptxAltText,
  auditPptxTransitionsAndAnimations,
  computePptxDeckStats,
  exportPptxOutlineScript,
  extractPptxHyperlinks,
  extractPptxOutline,
  type PptxAltTextAudit,
  type PptxDeckStats,
  type PptxMotionAudit,
  type PptxSlideOutlineItem,
} from "../adapters/office/pptxOutline";
import {
  createBetterOfficeCommandAdapter,
  type ChurchOfficeCommandAdapter,
} from "../adapters/office/commandAdapter";
import { OfficeRibbon, OfficeStatusBar } from "./OfficeRibbon";
import { BiblicalLanguagePopover } from "./BiblicalLanguagePopover";
import { PptxSlideshowOverlay } from "./PptxSlideshowOverlay";
import { loadKimjungchulFontBytes } from "../adapters/office/kimjungchulFontProvider";
import type { OfficeDocumentItem } from "../types/office";

type PresentationHandle = ReturnType<typeof import("@betteroffice/pptx").openPresentation>;

// 화면에 표시할 때만 1을 더한다. renderPng는 첫 장부터 0으로 센다.
function renderSlidePng(handle: PresentationHandle, index: number) {
  return handle.renderPng({ slide: index }, { scale: 2, background: "slide" });
}

interface PptxFontRegistrar {
  registerFont(face: { family: string; bold?: boolean; italic?: boolean; bytes: Uint8Array }): unknown;
  registerFallbackFont(face: { family: string; bold?: boolean; italic?: boolean; bytes: Uint8Array }): unknown;
}

/**
 * BetterOffice PPTX WASM(@betteroffice/fonts-cjk 미설치 환경)에서 한글 폰트 로드 실패를 막기 위해
 * 김정철고딕/명조 OTF 바이트를 기본·폴백 폰트로 등록한다.
 */
async function registerKimjungchulOnPptx(target: PptxFontRegistrar, log?:Set<string>): Promise<void> {
  const [gothicReg, gothicBold, myungjoReg] = await Promise.all([
    loadKimjungchulFontBytes("gothic", false),
    loadKimjungchulFontBytes("gothic", true),
    loadKimjungchulFontBytes("myungjo", false),
  ]);
  if(log){
    log.add("김정철고딕 보통 · "+embeddingPolicy(gothicReg));
    log.add("김정철고딕 굵게 · "+embeddingPolicy(gothicBold));
    log.add("김정철명조 · "+embeddingPolicy(myungjoReg));
    if(gothicReg) log.add("기본 대체 글꼴 등록 · 김정철고딕");
  }
  const registerPair = async (family: string, reg: Uint8Array | null, bold: Uint8Array | null) => {
    if (reg) {
      await target.registerFont({ family, bold: false, italic: false, bytes: reg.slice() });
    }
    if (bold) {
      await target.registerFont({ family, bold: true, italic: false, bytes: bold.slice() });
    }
  };
  await registerPair("KimjungchulGothic", gothicReg, gothicBold);
  await registerPair("김정철고딕", gothicReg, gothicBold);
  if (myungjoReg) {
    await registerPair("KimjungchulMyungjo", myungjoReg, null);
    await registerPair("김정철명조", myungjoReg, null);
  }
  if (gothicReg) {
    await target.registerFallbackFont({
      family: "KimjungchulGothic",
      bold: false,
      italic: false,
      bytes: gothicReg.slice(),
    });
  }
  if (gothicBold) {
    await target.registerFallbackFont({
      family: "KimjungchulGothic",
      bold: true,
      italic: false,
      bytes: gothicBold.slice(),
    });
  }
}

export interface PptxEditorPanelProps {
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

/**
 * BetterOffice Rust/WASM PPTX 공식 React 에디터 (@betteroffice/pptx-react@0.6.1, Apache-2.0).
 * 빈 신규 프레젠테이션은 PptxGenJS(MIT)로 유효한 초기 PPTX를 자동 생성해 즉시 편집한다.
 */
export default function PptxEditorPanel({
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
}: PptxEditorPanelProps) {
  const editorApiRef = useRef<PptxAsyncEditorApi | null>(null);
  const workspaceApi = useOfficeStorage();
  const [commands, setCommands] = useState<ChurchOfficeCommandAdapter | null>(null);

  const [fileBytes, setFileBytes] = useState<Uint8Array | null>(null);
  const [loading, setLoading] = useState(true);
  const [onlyOfficeReady, setOnlyOfficeReady] = useState(false);
  const [mountNonce, setMountNonce] = useState(0);

  // PPTX-01: 전체 화면 슬라이드쇼 상태 (열린 PresentationHandle 보관 후 종료 시 dispose)
  const [slideshowOpen, setSlideshowOpen] = useState(false);
  const [slideshowCount, setSlideshowCount] = useState(0);
  const [slideshowNotes, setSlideshowNotes] = useState<string[]>([]);
  const slideshowHandleRef = useRef<PresentationHandle | null>(null);
  // PPTX-02: 전체/선택 슬라이드 PDF 내보내기(1/2/4/6장 유인물 지원) 진행 상태
  const [exportingPdf, setExportingPdf] = useState(false);
  const [pdfSlidesPerPage, setPdfSlidesPerPage] = useState<1 | 2 | 4 | 6>(1);
  const [pdfSlideRange, setPdfSlideRange] = useState("");
  // PPTX-03: 발표자 노트 패널 상태
  const [notesOpen, setNotesOpen] = useState(false);
  const [notesSlides, setNotesSlides] = useState<Array<{ id: string; index: number }>>([]);
  const [selectedNoteSlideId, setSelectedNoteSlideId] = useState("");
  // PPTX-249/250/248: 슬라이드 개요 보기, 텍스트 검색 및 대체 텍스트 접근성 검사
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [outlineItems, setOutlineItems] = useState<PptxSlideOutlineItem[]>([]);
  const [outlineQuery, setOutlineQuery] = useState("");
  const [motionAudit, setMotionAudit] = useState<PptxMotionAudit | null>(null);
  const [linkCount, setLinkCount] = useState(0);
  const [altAudit, setAltAudit] = useState<PptxAltTextAudit | null>(null);
  const [deckStats, setDeckStats] = useState<PptxDeckStats | null>(null);
  const [noteText, setNoteText] = useState("");
  const [savingNote, setSavingNote] = useState(false);

  const serialize = useCallback(async () => editorApiRef.current?.save(), []);

  const disposeSlideshowHandle = useCallback(() => {
    slideshowHandleRef.current?.dispose();
    slideshowHandleRef.current = null;
  }, []);

  useEffect(() => disposeSlideshowHandle, [disposeSlideshowHandle]);

  const handleExportFullPdf = () => {
    if(editorApiRef.current) setExportingPdf(true);
  };

  async function preparePdf(signal:AbortSignal) {
    const api=editorApiRef.current;
    if(!api) throw new Error("편집기 준비 후 다시 시도하세요.");
    const [bytes,mod]=await Promise.all([api.save(),import("@betteroffice/pptx")]);
    signal.throwIfAborted();
    await mod.initWasm();
    signal.throwIfAborted();
    const opened=mod.openPresentation(bytes);
    try {
      const fonts=new Set<string>();
      const seen=new Set<string>();
      let koreanFallback=false;
      await registerKimjungchulOnPptx(opened,fonts);
      const snap=opened.snapshot();
      return {
        fonts,count:snap.slides.length,width:snap.widthEmu>0?snap.widthEmu/12700:720,
        height:snap.heightEmu>0?snap.heightEmu/12700:405,
        dispose:()=>opened.dispose(),
        async render(index:number,quality:1|2) {
          try {
            const scan=await mod.fontPreflight(bytes,index);
            if(!scan.complete) fonts.add("일부 글꼴 규칙 확인 불가");
            for(const face of scan.faces) {
              signal.throwIfAborted();
              const key=JSON.stringify([face.family,face.bold,face.italic]);
              if(seen.has(key)) continue;
              seen.add(key);
              const replacement=resolveMetricCompatFace(face.family,face.bold,face.italic);
              if(!replacement || replacement.family===face.family) continue;
              try {
                const data=new Uint8Array(await loadBundledFontBytes(replacement));
                await opened.registerFont({...face,bytes:data});
                fonts.add(face.family+" → "+replacement.family+" · "+embeddingPolicy(data));
              } catch {
                fonts.add(face.family+" · 호환 글꼴 등록 실패");
              }
            }
          } catch {fonts.add("일부 슬라이드 글꼴 확인 불가");}
          signal.throwIfAborted();
          const render=()=>opened.renderPng({slide:index},{scale:quality,background:"slide",signal});
          try {
            return await render();
          } catch(error) {
            if(koreanFallback || !(error instanceof Error) ||
              !/Noto Sans KR .*could not load/.test(error.message)) throw error;
            signal.throwIfAborted();
            const normal=await loadKimjungchulFontBytes("gothic",false);
            const bold=await loadKimjungchulFontBytes("gothic",true);
            if(!normal) throw new Error("한국어 대체 글꼴을 불러오지 못했습니다. 글꼴 파일을 확인하세요.");
            for(const weight of [false,true]){
              opened.registerFallbackFont({family:"Noto Sans KR",bold:weight,bytes:weight && bold?bold:normal});
            }
            koreanFallback=true;
            fonts.add("Noto Sans KR → 김정철고딕 · 한국어 대체 글꼴");
            return render();
          }
        },
      };
    } catch(error) {
      opened.dispose();
      throw error;
    }
  }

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
  } = useOfficeFile(doc, "PPTX", canEdit, serialize, onUpdated, {
    onPrint: () => void handleExportFullPdf(),
  });
  const engine = useEngineLifecycle(fileBytes, editorApiRef, reportError, setMessage);

  const handleStartSlideshow = useCallback(async () => {
    const api = editorApiRef.current;
    if (!api) return;
    setMessage("슬라이드쇼 준비 중...");
    try {
      disposeSlideshowHandle();
      const [bytes, pptxMod] = await Promise.all([api.save(), import("@betteroffice/pptx")]);
      await pptxMod.initWasm();
      const opened = pptxMod.openPresentation(bytes);
      await registerKimjungchulOnPptx(opened);
      const snap = opened.snapshot();
      if (!snap.slides.length) {
        opened.dispose();
        setMessage("재생할 슬라이드가 없습니다.");
        return;
      }
      slideshowHandleRef.current = opened;
      setSlideshowCount(snap.slides.length);
      const notesArr = snap.slides.map((s) => {
        const maybe = s as unknown as { notes?: string | null; notesText?: string | null };
        return maybe.notesText ?? maybe.notes ?? "";
      });
      setSlideshowNotes(notesArr);
      setSlideshowOpen(true);
      setMessage("편집기 준비 완료");
    } catch (err) {
      reportError(err);
    }
  }, [disposeSlideshowHandle, reportError, setMessage]);

  const renderSlidePngForShow = useCallback(async (zeroBasedIndex: number) => {
    const handle = slideshowHandleRef.current;
    if (!handle) throw new Error("슬라이드쇼 세션이 닫혔습니다.");
    return renderSlidePng(handle, zeroBasedIndex);
  }, []);

  const loadSlideNotesList = useCallback(async () => {
    const api = editorApiRef.current;
    if (!api) return;
    try {
      const handle = await api.handleAsync();
      const snap = await handle.snapshot();
      const items = snap.slides.map((s, idx) => ({ id: s.id, index: idx + 1 }));
      setNotesSlides(items);
      if (items.length > 0) {
        const targetId = items.some((s) => s.id === selectedNoteSlideId)
          ? selectedNoteSlideId
          : items[0].id;
        setSelectedNoteSlideId(targetId);
      }
    } catch {
      // ignore
    }
  }, [selectedNoteSlideId]);

  const handleSaveSpeakerNote = useCallback(async () => {
    const api = editorApiRef.current;
    if (!api || !selectedNoteSlideId || !canEdit) return;
    setSavingNote(true);
    try {
      const handle = await api.handleAsync();
      await handle.setSlideNotes(selectedNoteSlideId, noteText);
      markDirty();
      setMessage("발표자 노트가 슬라이드에 반영되었습니다.");
    } catch (err) {
      reportError(err);
    } finally {
      setSavingNote(false);
    }
  }, [canEdit, markDirty, noteText, reportError, selectedNoteSlideId, setMessage]);

  // F5 단축키로 슬라이드쇼 시작
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (editorShortcut(editorRoot.current,e) && e.key === "F5" && !slideshowOpen && commands) {
        e.preventDefault();
        void handleStartSlideshow();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [commands, handleStartSlideshow, slideshowOpen]);

  const bundledFonts = useMemo(() => {
    const arial = resolveMetricCompatFace("Arial", false, false);
    const arialBold = resolveMetricCompatFace("Arial", true, false);
    return [arial, arialBold]
      .filter((f): f is NonNullable<typeof f> => Boolean(f))
      .map((face) => ({ face }));
  }, []);

  useEffect(() => {
    if (savedVersion.current === doc.version) return;
    savedVersion.current = null;
    const controller = new AbortController();
    const loadPptx = async () => {
      setFailed(false);
      setFileBytes(null);
      setCommands(null);
      editorApiRef.current = null;
      setLoading(true);
      setMessage("PPTX 프레젠테이션을 불러오는 중...");
      try {
        void workspaceApi
          .getOnlyOfficeConfig(doc.id)
          .then((cfg) => {
            if (!controller.signal.aborted) setOnlyOfficeReady(Boolean(cfg.configured));
          })
          .catch(() => {});

        const { buffer, etag } = await workspaceApi.getDocumentBytes(doc.id);
        let bytes: Uint8Array;
        if (buffer.byteLength === 0) {
          const PptxGenJS = (await import("pptxgenjs")).default;
          const pptx = new PptxGenJS();
          pptx.layout = "LAYOUT_WIDE";
          const slide = pptx.addSlide();
          slide.addText(doc.title, {
            x: 0.8,
            y: 1.5,
            w: 11.5,
            h: 1.2,
            fontSize: 36,
            bold: true,
            fontFace: "KimjungchulGothic",
          });
          slide.addText("슬라이드 내용을 편집하세요.", {
            x: 0.8,
            y: 3.0,
            w: 11.5,
            h: 1.0,
            fontSize: 20,
            fontFace: "KimjungchulGothic",
          });
          bytes = (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
        } else {
          if (controller.signal.aborted) return;
          const { validateOfficeOpen } = await import("../adapters/office/validateOfficeOpen");
          if (controller.signal.aborted) return;
          bytes = await validateOfficeOpen(buffer, "pptx", controller.signal);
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
    void loadPptx();
    return () => {
      controller.abort();
    };
  }, [doc.id, doc.version]);

  return (
    <section ref={editorRoot} data-office-editor={doc.id}
      className={
        fullScreen
          ? "bg-white flex flex-col flex-1 min-h-0 h-full w-full overflow-hidden"
          : "bg-white rounded-2xl border-2 border-amber-200 overflow-hidden shadow-sm flex flex-col h-[calc(100vh-140px)] min-h-[640px]"
      }
    >
      {exportingPdf && <PdfOutputDialog initial={{
        title:doc.title.replace(/\.pptx$/i,""),author:"",subject:"",paper:"auto",scale:100,
        reverse:false,range:pdfSlideRange,perPage:pdfSlidesPerPage,quality:2,
      }} prepare={preparePdf} close={()=>setExportingPdf(false)}/>}
      <OfficeRibbon
        versions={versions}
        recovery={recovery}
        properties={properties}
        docTypeBadge="PPTX"
        badgeColorClass="bg-amber-600"
        title={doc.title}
        version={doc.version}
        engineLabel="BetterOffice PPTX WASM (0.6.1)"
        canEdit={canEdit}
        saving={saving}
        loading={loading || !commands}
        statusTone={failed ? "error" : loading || saving || !commands ? "working" : "ok"}
        statusMessage={message}
        commandAdapter={commands}
        onDownload={() => void write("original")}
        onCopy={() => void write("copy")}
        onSave={() => void write("save")}
        onPrint={() => void handleExportFullPdf()}
        onSubmitApproval={onSubmitApproval}
        onSwitchOnlyOffice={onlyOfficeReady ? onSwitchOnlyOffice : undefined}
        onCreateNew={onCreateNew}
        onRename={onRename}
        onDelete={onDelete}
        onClose={onClose}
        unsaved={dirty}
        extraControls={
          <div className="inline-flex items-center gap-2 ml-2">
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
              onClick={() => void handleStartSlideshow()}
              className="px-2.5 py-1 rounded bg-[#1b3c73] hover:bg-[#142d57] text-white text-xs font-semibold inline-flex items-center gap-1 disabled:opacity-40"
              title="전체 화면 슬라이드쇼 시작 (F5)"
            >
              <Play className="w-3.5 h-3.5" />
              슬라이드쇼
            </button>
            <div className="inline-flex items-center rounded border border-slate-200 bg-white overflow-hidden">
              <button
                type="button"
                disabled={!commands || exportingPdf}
                onClick={() => void handleExportFullPdf()}
                className="px-2 py-1 hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40"
                title="PDF 출력 설정 (Ctrl+P)"
              >
                <FileDown className="w-3.5 h-3.5" />
                PDF
              </button>
              <select
                aria-label="PDF 유인물 배치"
                value={pdfSlidesPerPage}
                onChange={(e) => setPdfSlidesPerPage(Number(e.target.value) as 1 | 2 | 4 | 6)}
                className="px-1.5 py-1 border-l border-slate-200 bg-slate-50 text-[11px] text-slate-600"
              >
                <option value={1}>1장/쪽</option>
                <option value={2}>유인물 2장</option>
                <option value={4}>유인물 4장</option>
                <option value={6}>유인물 6장</option>
              </select>
              <input
                type="text"
                aria-label="PDF 슬라이드 범위"
                value={pdfSlideRange}
                onChange={(e) => setPdfSlideRange(e.target.value)}
                placeholder="전체 (예: 1-3)"
                title="선택 슬라이드 범위 지정 (예: 1-3, 5 / 비우면 전체)"
                className="w-20 px-1.5 py-1 border-l border-slate-200 bg-white text-[11px] text-slate-700 focus:outline-none"
              />
            </div>
            <div className="relative inline-flex items-center">
              <button
                type="button"
                disabled={!commands}
                onClick={async () => {
                  const next = !outlineOpen;
                  setOutlineOpen(next);
                  if (next) {
                    try {
                      const bytes = await editorApiRef.current?.save();
                      if (bytes) {
                        const u8 = new Uint8Array(bytes);
                        const [items, audit, stats, motion, links] = await Promise.all([
                          extractPptxOutline(u8),
                          auditPptxAltText(u8),
                          computePptxDeckStats(u8),
                          auditPptxTransitionsAndAnimations(u8),
                          extractPptxHyperlinks(u8),
                        ]);
                        setOutlineItems(items);
                        setAltAudit(audit);
                        setDeckStats(stats);
                        setMotionAudit(motion);
                        setLinkCount(links.length);
                      }
                    } catch {
                      // ignore
                    }
                  }
                }}
                className={`px-2 py-1 rounded border text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40 ${
                  outlineOpen
                    ? "border-[#1b3c73] bg-[#f0f4fa] text-[#1b3c73]"
                    : "border-slate-200 bg-white hover:bg-slate-50 text-slate-700"
                }`}
                title="슬라이드 텍스트 개요 보기 및 검색 (PPTX-249/250)"
              >
                <ListTree className="w-3.5 h-3.5" />
                개요
              </button>
              {outlineOpen && (
                <div className="absolute right-0 top-full mt-1 z-30 bg-white border border-slate-200 rounded-lg shadow-xl p-3 w-80 max-h-80 overflow-y-auto text-xs space-y-2">
                  <div className="flex items-center justify-between pb-1 border-b border-slate-100">
                    <span className="font-bold text-slate-800">
                      슬라이드 개요 ({outlineItems.length}장
                      {deckStats ? ` · ${deckStats.aspectLabel} · 약 ${deckStats.estimatedMinutes}분` : ""})
                    </span>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            const bytes = await editorApiRef.current?.save();
                            if (!bytes) return;
                            const md = await exportPptxOutlineScript(new Uint8Array(bytes));
                            const url = URL.createObjectURL(new Blob([md], { type: "text/markdown;charset=utf-8" }));
                            const link = document.createElement("a");
                            link.href = url;
                            link.download = downloadName(`${doc.title.replace(/\.pptx$/i, "")}_대본`, "md");
                            link.click();
                            setTimeout(() => URL.revokeObjectURL(url), 15000);
                            setMessage("발표 대본(.md) 내보내기 완료");
                          } catch (err) {
                            reportError(err);
                          }
                        }}
                        className="px-1.5 py-0.5 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 text-[10px] font-medium"
                      >
                        대본(.md)
                      </button>
                      <button
                        type="button"
                        onClick={() => setOutlineOpen(false)}
                        className="text-slate-400 hover:text-slate-600 text-[11px]"
                      >
                        닫기
                      </button>
                    </div>
                  </div>
                  <input
                    type="search"
                    value={outlineQuery}
                    onChange={(e) => setOutlineQuery(e.target.value)}
                    placeholder="슬라이드 텍스트 검색..."
                    className="w-full px-2 py-1 rounded border border-slate-200 text-xs"
                  />
                  {altAudit && altAudit.totalImages > 0 && (
                    <div
                      className={`px-2 py-1 rounded text-[11px] ${
                        altAudit.missingAltCount > 0
                          ? "bg-amber-50 text-amber-800 border border-amber-200"
                          : "bg-emerald-50 text-emerald-800 border border-emerald-200"
                      }`}
                    >
                      {altAudit.missingAltCount > 0
                        ? `접근성 안내: 그림 ${altAudit.totalImages}개 중 ${altAudit.missingAltCount}개에 대체 텍스트 누락`
                        : `접근성 양호: 그림 ${altAudit.totalImages}개 모두 대체 텍스트 포함`}
                    </div>
                  )}
                  {(linkCount > 0 || (motionAudit && (motionAudit.transitionSlideCount > 0 || motionAudit.animatedSlideCount > 0))) && (
                    <div className="px-2 py-1 rounded bg-slate-50 border border-slate-200 text-[10px] text-slate-600 flex flex-wrap gap-2">
                      {linkCount > 0 && <span>링크 {linkCount}건</span>}
                      {motionAudit && motionAudit.transitionSlideCount > 0 && (
                        <span>전환 보존 {motionAudit.transitionSlideCount}장</span>
                      )}
                      {motionAudit && motionAudit.animatedSlideCount > 0 && (
                        <span>애니메이션 보존 {motionAudit.animatedSlideCount}장</span>
                      )}
                    </div>
                  )}
                  <div className="space-y-1.5">
                    {outlineItems
                      .filter((it) => {
                        const q = outlineQuery.trim().toLowerCase();
                        if (!q) return true;
                        return it.texts.some((t) => t.toLowerCase().includes(q));
                      })
                      .map((it) => (
                        <div key={it.slideNumber} className="p-2 rounded border border-slate-100 bg-slate-50/60">
                          <div className="font-semibold text-slate-800">
                            {it.slideNumber}. {it.title}
                          </div>
                          {it.texts.length > 1 && (
                            <p className="text-[11px] text-slate-500 mt-0.5 line-clamp-2">
                              {it.texts.slice(1).join(" · ")}
                            </p>
                          )}
                        </div>
                      ))}
                  </div>
                </div>
              )}
            </div>
            <button
              type="button"
              disabled={!commands}
              onClick={() => {
                const next = !notesOpen;
                setNotesOpen(next);
                if (next) void loadSlideNotesList();
              }}
              className={`px-2 py-1 rounded border text-xs font-medium inline-flex items-center gap-1 disabled:opacity-40 ${
                notesOpen
                  ? "border-[#1b3c73] bg-[#f0f4fa] text-[#1b3c73]"
                  : "border-slate-200 bg-white hover:bg-slate-50 text-slate-700"
              }`}
              title="발표자 노트 편집 패널 열기/닫기"
            >
              <StickyNote className="w-3.5 h-3.5" />
              발표자 노트
            </button>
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
      ) : failed && !commands ? (
        <div className="flex-1 min-h-0 p-12 text-center text-sm text-slate-600 flex flex-col items-center justify-center gap-3">
          <p className="text-rose-700 font-medium">{message}</p>
          <button
            type="button"
            onClick={() => {
              setFailed(false);
              setMessage("PPTX 편집기를 다시 초기화하는 중...");
              setMountNonce((n) => n + 1);
            }}
            className="px-3.5 py-1.5 rounded bg-[#1b3c73] hover:bg-[#142d57] text-white text-xs font-semibold"
          >
            편집기 다시 불러오기
          </button>
        </div>
      ) : (
        <div
          className="hanabok-office-canvas flex-1 min-h-0 w-full h-full overflow-hidden flex flex-col [&>*]:flex-1 [&>*]:min-h-0 [&>*]:w-full [&>*]:h-full"
          onPointerDown={(e) => {
            if (!e.isPrimary || e.button !== 0) return;
            const api = editorApiRef.current;
            if (!api) return;
            const target = e.target as HTMLElement | null;
            if (!target) return;
            if (
              target.closest(
                'button, input, textarea, select, a, [role="menu"], [role="menuitem"], [role="toolbar"], [role="option"], [role="listbox"], [data-testid^="pptx-resize-"], [data-testid*="thumbnail"], [data-testid="pptx-slide-mirror"]',
              )
            ) {
              return;
            }
            const toolState = api.commands.getState("tool");
            if (toolState?.value && toolState.value !== "select") return;
            const canvas = e.currentTarget.querySelector('canvas[data-testid="pptx-slide-canvas"]');
            if (!canvas) return;
            // 슬라이드 바깥 여백 또는 슬라이드 내 빈 영역 클릭 시 선택 해제
            const inSlideStage = target === canvas || target.contains(canvas);
            if (!inSlideStage) return;
            const clientX = e.clientX;
            const clientY = e.clientY;
            void Promise.resolve(api.getPositionAtPoint(clientX, clientY))
              .then((hit) => {
                if (!hit) {
                  return api.clearSelection();
                }
              })
              .catch(() => {});
          }}
          onKeyDownCapture={(e) => {
            if (e.key !== "Escape" || slideshowOpen) return;
            const target = e.target as HTMLElement | null;
            if (
              target &&
              (target.tagName === "INPUT" ||
                target.tagName === "TEXTAREA" ||
                target.tagName === "SELECT")
            ) {
              return;
            }
            void Promise.resolve(editorApiRef.current?.clearSelection()).catch(() => {});
          }}
        >
          <PptxEditor
            showToolbar={false}
            key={`${doc.id}-${mountNonce}-${engine.attempt}`}
            className="w-full h-full"
            style={{ width: "100%", height: "100%" }}
            file={fileBytes}
            fonts={bundledFonts}
            fileName={`${doc.title}.pptx`}
            i18n={ko}
            readOnly={!canEdit}
            downloadOnSave={false}
            onDocumentChange={() => markDirty()}
            onReady={(api) => {
              if (!engine.acceptReady()) return;
              editorApiRef.current = api;
              setMessage("편집기 준비 완료");
              setCommands(createBetterOfficeCommandAdapter("betteroffice-pptx", api.commands));
              void api
                .handleAsync()
                .then((handle) => registerKimjungchulOnPptx(handle))
                .then(() => api.refresh())
                .catch(() => {});
            }}
            onSave={(bytes) => void write("save", bytes)}
            onError={engine.onError}
          />
        </div>
      )}

      {notesOpen && (
        <div className="border-t border-slate-200 bg-[#faf9f5] px-4 py-2.5 shrink-0 space-y-2 text-xs">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <span className="font-bold text-slate-800">발표자 노트</span>
              <select
                value={selectedNoteSlideId}
                onChange={(e) => setSelectedNoteSlideId(e.target.value)}
                className="px-2 py-1 rounded border border-slate-300 bg-white text-xs"
              >
                {notesSlides.map((s) => (
                  <option key={s.id} value={s.id}>
                    슬라이드 {s.index}
                  </option>
                ))}
              </select>
            </div>
            {canEdit && (
              <button
                type="button"
                disabled={savingNote || !selectedNoteSlideId}
                onClick={() => void handleSaveSpeakerNote()}
                className="px-3 py-1 rounded bg-[#1b3c73] hover:bg-[#142d57] text-white font-semibold disabled:opacity-40"
              >
                {savingNote ? "적용 중..." : "노트 반영"}
              </button>
            )}
          </div>
          <textarea
            rows={2}
            value={noteText}
            onChange={(e) => setNoteText(e.target.value)}
            readOnly={!canEdit}
            placeholder="발표 시 참고할 메모나 설교·강의 요점을 입력하세요..."
            className="w-full px-3 py-1.5 rounded border border-slate-300 bg-white text-xs resize-none"
          />
        </div>
      )}

      <OfficeStatusBar
        sync={{documentId:doc.id, version:doc.version, dirty, saving, failed}}
        storageLabel="워크스페이스"
        engineLabel="BetterOffice PPTX WASM (Apache-2.0)"
        version={doc.version}
        canEdit={canEdit}
        extraText={autoSaveEnabled ? "자동 저장 활성 · F5 슬라이드쇼 · Ctrl+S 저장" : "수동 저장 · F5 슬라이드쇼"}
        onZoom={(scale) => void commands?.execute("zoom", { scale })}
      />

      {slideshowOpen && slideshowCount > 0 && (
        <PptxSlideshowOverlay
          title={doc.title}
          slideCount={slideshowCount}
          slideNotes={slideshowNotes}
          renderSlidePng={renderSlidePngForShow}
          onClose={() => {
            setSlideshowOpen(false);
            disposeSlideshowHandle();
          }}
        />
      )}
    </section>
  );
}
