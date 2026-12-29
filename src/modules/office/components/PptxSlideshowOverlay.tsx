import { editorShortcut } from "../adapters/office/commandRouting";
import { useCallback, useEffect, useRef, useState } from "react";
import {
  ChevronLeft,
  ChevronRight,
  Columns2,
  Loader2,
  Maximize2,
  Minimize2,
  MonitorOff,
  X,
} from "lucide-react";
import { formatSlideshowTimer } from "../adapters/office/pptxOutline";

export interface PptxSlideshowOverlayProps {
  title: string;
  slideCount: number;
  initialSlide?: number; // 0-based
  /** 슬라이드별 발표자 노트 (0-based 인덱스) */
  slideNotes?: readonly string[];
  renderSlidePng: (slideIndexZeroBased: number) => Promise<Uint8Array>;
  onClose: () => void;
}

const formatElapsed = formatSlideshowTimer;

/**
 * PPTX-01: 전체 화면 슬라이드쇼 + 발표자 도구(Presenter View) 오버레이.
 * - Fullscreen API 진입 및 ESC/종료 시 자동 복귀
 * - 키보드(→/Space/Enter/PageDown, ←/Backspace/PageUp, Home/End, B 검은 화면, W 흰 화면, P 발표자 도구, 숫자+Enter 이동, Esc 종료)
 * - 발표자 도구: 현재 슬라이드 + 다음 슬라이드 미리보기 + 발표자 노트 + 경과 타이머
 */
export function PptxSlideshowOverlay({
  title,
  slideCount,
  initialSlide = 0,
  slideNotes = [],
  renderSlidePng,
  onClose,
}: PptxSlideshowOverlayProps) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const urlCacheRef = useRef<Map<number, string>>(new Map());
  const inFlightRef = useRef<Map<number, Promise<string>>>(new Map());
  const jumpBufferRef = useRef("");

  const [current, setCurrent] = useState(() =>
    Math.max(0, Math.min(Math.max(0, slideCount - 1), initialSlide)),
  );
  const [imageUrl, setImageUrl] = useState<string | null>(null);
  const [nextImageUrl, setNextImageUrl] = useState<string | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [screenBlank, setScreenBlank] = useState<"none" | "black" | "white">("none");
  const [presenterMode, setPresenterMode] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [elapsedSec, setElapsedSec] = useState(0);

  const loadSlideUrl = useCallback(
    async (idx: number): Promise<string> => {
      const cached = urlCacheRef.current.get(idx);
      if (cached) return cached;
      let pending = inFlightRef.current.get(idx);
      if (!pending) {
        pending = renderSlidePng(idx).then((bytes) => {
          const copy = new Uint8Array(bytes.byteLength);
          copy.set(bytes);
          const url = URL.createObjectURL(new Blob([copy], { type: "image/png" }));
          urlCacheRef.current.set(idx, url);
          inFlightRef.current.delete(idx);
          return url;
        });
        inFlightRef.current.set(idx, pending);
      }
      return pending;
    },
    [renderSlidePng],
  );

  // Fullscreen 진입 시도
  useEffect(() => {
    const el = rootRef.current;
    if (el && typeof el.requestFullscreen === "function") {
      el.requestFullscreen().catch(() => {});
    }
    const onFsChange = () => {
      setIsFullscreen(Boolean(document.fullscreenElement));
    };
    document.addEventListener("fullscreenchange", onFsChange);
    return () => {
      document.removeEventListener("fullscreenchange", onFsChange);
      if (document.fullscreenElement) {
        document.exitFullscreen().catch(() => {});
      }
    };
  }, []);

  // Object URL 정리
  useEffect(() => {
    return () => {
      for (const url of urlCacheRef.current.values()) {
        URL.revokeObjectURL(url);
      }
      urlCacheRef.current.clear();
    };
  }, []);

  // 발표 경과 타이머
  useEffect(() => {
    const id = window.setInterval(() => setElapsedSec((s) => s + 1), 1000);
    return () => window.clearInterval(id);
  }, []);

  // 현재 슬라이드 로드 + 다음 슬라이드 프리페치(발표자 도구 미리보기 포함)
  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError("");
    void loadSlideUrl(current)
      .then((url) => {
        if (!cancelled) {
          setImageUrl(url);
          setLoading(false);
        }
        if (current + 1 < slideCount) {
          void loadSlideUrl(current + 1)
            .then((nextUrl) => {
              if (!cancelled) setNextImageUrl(nextUrl);
            })
            .catch(() => {});
        } else if (!cancelled) {
          setNextImageUrl(null);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : "슬라이드를 렌더링하지 못했습니다.");
          setLoading(false);
        }
      });
    return () => {
      cancelled = true;
    };
  }, [current, loadSlideUrl, slideCount]);

  const goNext = useCallback(() => {
    setScreenBlank("none");
    setCurrent((prev) => Math.min(slideCount - 1, prev + 1));
  }, [slideCount]);

  const goPrev = useCallback(() => {
    setScreenBlank("none");
    setCurrent((prev) => Math.max(0, prev - 1));
  }, []);

  const toggleFullscreen = useCallback(() => {
    const el = rootRef.current;
    if (!el) return;
    if (document.fullscreenElement) {
      document.exitFullscreen().catch(() => {});
    } else if (typeof el.requestFullscreen === "function") {
      el.requestFullscreen().catch(() => {});
    }
  }, []);

  useEffect(()=>{rootRef.current?.focus();},[]);
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!editorShortcut(rootRef.current,e) || e.metaKey || e.ctrlKey || e.altKey) return;
      if ((e.key==="Enter" || e.key===" ") && e.target instanceof HTMLButtonElement) return;
      if (e.key >= "0" && e.key <= "9") {
        jumpBufferRef.current = (jumpBufferRef.current + e.key).slice(-3);
        return;
      }
      if (e.key === "Enter" && jumpBufferRef.current) {
        e.preventDefault();
        const target = Number(jumpBufferRef.current);
        jumpBufferRef.current = "";
        if (target >= 1 && target <= slideCount) {
          setScreenBlank("none");
          setCurrent(target - 1);
        }
        return;
      }
      jumpBufferRef.current = "";

      if (e.key === "Escape") {
        e.preventDefault();
        onClose();
      } else if (
        e.key === "ArrowRight" ||
        e.key === " " ||
        e.key === "Enter" ||
        e.key === "PageDown"
      ) {
        e.preventDefault();
        goNext();
      } else if (e.key === "ArrowLeft" || e.key === "Backspace" || e.key === "PageUp") {
        e.preventDefault();
        goPrev();
      } else if (e.key === "Home") {
        e.preventDefault();
        setScreenBlank("none");
        setCurrent(0);
      } else if (e.key === "End") {
        e.preventDefault();
        setScreenBlank("none");
        setCurrent(Math.max(0, slideCount - 1));
      } else if (e.key.toLowerCase() === "b") {
        e.preventDefault();
        setScreenBlank((prev) => (prev === "black" ? "none" : "black"));
      } else if (e.key.toLowerCase() === "w") {
        e.preventDefault();
        setScreenBlank((prev) => (prev === "white" ? "none" : "white"));
      } else if (e.key.toLowerCase() === "p") {
        e.preventDefault();
        setPresenterMode((v) => !v);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [goNext, goPrev, onClose, slideCount]);

  const currentNote = slideNotes[current]?.trim() || "";

  return (
    <div
      ref={rootRef} tabIndex={-1}
      role="dialog"
      aria-modal="true"
      aria-label={`${title} 슬라이드쇼`}
      className="fixed inset-0 z-50 bg-black flex flex-col items-center justify-center select-none"
    >
      {/* 슬라이드 표시 영역 (일반 전체 화면 / 발표자 도구 분할 모드) */}
      <div className="flex-1 min-h-0 w-full flex overflow-hidden">
        <div
          onClick={goNext}
          className={`flex-1 min-w-0 h-full flex items-center justify-center p-4 cursor-pointer ${
            screenBlank === "white" ? "bg-white" : "bg-black"
          }`}
        >
          {screenBlank !== "none" ? null : loading && !imageUrl ? (
            <div className="text-white/80 text-sm flex items-center gap-2">
              <Loader2 className="w-5 h-5 animate-spin" />
              슬라이드 {current + 1} 렌더링 중...
            </div>
          ) : error ? (
            <div className="text-rose-300 text-sm">{error}</div>
          ) : imageUrl ? (
            <img
              src={imageUrl}
              alt={`${title} 슬라이드 ${current + 1}`}
              className="max-w-full max-h-full object-contain shadow-2xl"
              draggable={false}
            />
          ) : null}
        </div>

        {/* 발표자 도구(Presenter View) 사이드 패널 */}
        {presenterMode && (
          <aside className="w-80 lg:w-96 bg-slate-950 border-l border-white/10 text-white p-4 flex flex-col gap-4 shrink-0 overflow-y-auto">
            <div className="flex items-center justify-between text-xs border-b border-white/10 pb-2">
              <span className="font-bold text-sky-300">발표자 도구</span>
              <span className="tabular-nums text-white/80 font-mono">
                {formatElapsed(elapsedSec)}
              </span>
            </div>

            <div className="space-y-1.5">
              <div className="text-[11px] font-semibold text-white/60">
                다음 슬라이드 {current + 2 <= slideCount ? `(${current + 2} / ${slideCount})` : "(마지막)"}
              </div>
              <div className="aspect-video w-full rounded bg-black/80 border border-white/10 flex items-center justify-center overflow-hidden">
                {nextImageUrl ? (
                  <img
                    src={nextImageUrl}
                    alt={`다음 슬라이드 ${current + 2}`}
                    className="max-w-full max-h-full object-contain"
                    draggable={false}
                  />
                ) : (
                  <span className="text-[11px] text-white/40">마지막 슬라이드입니다</span>
                )}
              </div>
            </div>

            <div className="flex-1 min-h-0 flex flex-col gap-1.5">
              <div className="text-[11px] font-semibold text-white/60">발표자 노트</div>
              <div className="flex-1 rounded bg-white/5 border border-white/10 p-3 text-xs leading-relaxed text-white/90 whitespace-pre-wrap overflow-y-auto">
                {currentNote || "이 슬라이드에 작성된 발표자 노트가 없습니다."}
              </div>
            </div>
          </aside>
        )}
      </div>

      {/* 하단 컨트롤 바 */}
      <div className="w-full bg-black/85 backdrop-blur-xs text-white px-4 py-2.5 flex items-center justify-between gap-3 text-xs border-t border-white/10">
        <div className="flex items-center gap-3 min-w-0">
          <span className="font-semibold truncate max-w-60">{title}</span>
          <span className="text-white/70 tabular-nums">
            {current + 1} / {slideCount}
          </span>
          <span className="text-white/50 tabular-nums hidden sm:inline">
            경과 {formatElapsed(elapsedSec)}
          </span>
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={goPrev}
            disabled={current === 0}
            className="p-1.5 rounded bg-white/10 hover:bg-white/20 disabled:opacity-30"
            aria-label="이전 슬라이드"
            title="이전 슬라이드 (←)"
          >
            <ChevronLeft className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={goNext}
            disabled={current >= slideCount - 1}
            className="p-1.5 rounded bg-white/10 hover:bg-white/20 disabled:opacity-30"
            aria-label="다음 슬라이드"
            title="다음 슬라이드 (→ / Space)"
          >
            <ChevronRight className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => setPresenterMode((v) => !v)}
            className={`px-2 py-1.5 rounded inline-flex items-center gap-1 ${
              presenterMode ? "bg-sky-600 text-white" : "bg-white/10 hover:bg-white/20"
            }`}
            title="발표자 도구 전환 (P)"
          >
            <Columns2 className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">발표자 도구</span>
          </button>
          <button
            type="button"
            onClick={() => setScreenBlank((prev) => (prev === "black" ? "none" : "black"))}
            className={`p-1.5 rounded ${
              screenBlank === "black" ? "bg-amber-600" : "bg-white/10 hover:bg-white/20"
            }`}
            aria-label="검은 화면 전환"
            title="검은 화면 전환 (B)"
          >
            <MonitorOff className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={toggleFullscreen}
            className="p-1.5 rounded bg-white/10 hover:bg-white/20"
            aria-label={isFullscreen ? "전체 화면 해제" : "전체 화면"}
            title="전체 화면 전환"
          >
            {isFullscreen ? <Minimize2 className="w-4 h-4" /> : <Maximize2 className="w-4 h-4" />}
          </button>
          <button
            type="button"
            onClick={onClose}
            className="px-2.5 py-1.5 rounded bg-rose-600 hover:bg-rose-700 font-semibold inline-flex items-center gap-1 ml-1"
          >
            <X className="w-3.5 h-3.5" />
            종료 (Esc)
          </button>
        </div>
      </div>
    </div>
  );
}
