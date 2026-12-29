import { useState } from "react";
import { Check, Copy, Languages, Plus, X } from "lucide-react";
import {
  AKKADIAN_CUNEIFORM_KEYS,
  AKKADIAN_TRANSLIT_KEYS,
  BIBLICAL_PRESETS,
  formatBiblicalInsert,
  GREEK_DIACRITICS,
  GREEK_KEYS,
  HEBREW_KEYS,
  HEBREW_NIQQUD,
  transliterateBiblical,
  type BiblicalKey,
  type BiblicalLanguageId,
} from "../adapters/office/biblicalLanguages";

export interface BiblicalLanguagePopoverProps {
  disabled?: boolean;
  /**
   * 현재 활성 편집기에 텍스트를 삽입한다.
   * true를 반환하면 본문 직접 삽입 완료, false를 반환하면 클립보드 복사로 안내한다.
   */
  onInsert?: (text: string) => Promise<boolean> | boolean;
  buttonLabel?: string;
}

const LANG_TABS: { id: BiblicalLanguageId; label: string; placeholder: string }[] = [
  { id: "greek", label: "헬라어", placeholder: "예: lo/gos → λόγος, a)ga/ph → ἀγάπη" },
  { id: "hebrew", label: "히브리어·아람어", placeholder: "예: shalom → שָׁלוֹם, chsd → חסד" },
  { id: "akkadian", label: "아카드어·음역", placeholder: "예: shulmu → šulmu, mi-sharu → mīšaru" },
];

export function BiblicalLanguagePopover({
  disabled = false,
  onInsert,
  buttonLabel = "원어",
}: BiblicalLanguagePopoverProps) {
  const [open, setOpen] = useState(false);
  const [lang, setLang] = useState<BiblicalLanguageId>("greek");
  const [rawInput, setRawInput] = useState("");
  const [draft, setDraft] = useState("");
  const [isolateRtl, setIsolateRtl] = useState(true);
  const [feedback, setFeedback] = useState("");

  const activeTab = LANG_TABS.find((t) => t.id === lang) ?? LANG_TABS[0];

  const updateRaw = (val: string) => {
    setRawInput(val);
    setDraft(transliterateBiblical(lang, val));
    setFeedback("");
  };

  const appendKey = (k: BiblicalKey) => {
    setDraft((prev) => (prev + k.char).normalize("NFC"));
    setFeedback("");
  };

  const deliverText = async (rawText: string, mode: "insert" | "copy") => {
    const formatted = formatBiblicalInsert(rawText, lang, { isolateRtl });
    if (!formatted) return;

    if (mode === "insert" && onInsert && !disabled) {
      try {
        const inserted = await onInsert(formatted);
        if (inserted) {
          setFeedback(`본문에 삽입됨: ${rawText}`);
          return;
        }
      } catch {
        // 클립보드 폴백
      }
    }

    try {
      await navigator.clipboard.writeText(formatted);
      setFeedback(
        mode === "insert"
          ? `클립보드 복사됨 (${rawText}) · Ctrl+V로 붙여넣으세요`
          : `복사됨: ${rawText}`,
      );
    } catch {
      setFeedback(`선택 후 복사하세요: ${rawText}`);
    }
  };

  const primaryKeys =
    lang === "greek" ? GREEK_KEYS : lang === "hebrew" ? HEBREW_KEYS : AKKADIAN_TRANSLIT_KEYS;
  const secondaryKeys =
    lang === "greek" ? GREEK_DIACRITICS : lang === "hebrew" ? HEBREW_NIQQUD : AKKADIAN_CUNEIFORM_KEYS;
  const secondaryTitle =
    lang === "greek"
      ? "기식 · 강세 · 이오타"
      : lang === "hebrew"
      ? "모음점(니쿠드) · 기호"
      : "대표 쐐기문자 (Cuneiform)";

  return (
    <div className="inline-flex items-center relative">
      <button
        type="button"
        onClick={() => setOpen((v) => !v)}
        className="px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium inline-flex items-center gap-1"
        title="성서 원어 입력기 (코이네 헬라어 · 성서 히브리어/아람어 · 아카드어/음역)"
        aria-expanded={open}
      >
        <Languages className="w-3.5 h-3.5 text-[#1b3c73]" />
        {buttonLabel}
      </button>

      {open && (
        <div
          role="dialog"
          aria-label="성서 원어 입력기"
          className="absolute left-0 top-full mt-1 z-40 bg-white border border-slate-200 rounded-lg shadow-xl p-3 w-[356px] max-w-[92vw] text-xs space-y-2.5 text-slate-800"
        >
          <div className="flex items-center justify-between pb-1.5 border-b border-slate-100">
            <span className="font-bold text-[#1b3c73] inline-flex items-center gap-1.5">
              <Languages className="w-3.5 h-3.5" />
              성서 원어 입력기
            </span>
            <button
              type="button"
              onClick={() => setOpen(false)}
              className="p-0.5 rounded text-slate-400 hover:text-slate-600 hover:bg-slate-100"
              aria-label="원어 입력기 닫기"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* 언어 탭 */}
          <div className="grid grid-cols-3 gap-1 bg-slate-100 p-0.5 rounded-md">
            {LANG_TABS.map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => {
                  setLang(t.id);
                  setRawInput("");
                  setDraft("");
                  setFeedback("");
                }}
                className={`py-1 px-1.5 rounded text-[11px] font-semibold transition-colors ${
                  lang === t.id
                    ? "bg-[#1b3c73] text-white shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          {/* 음가 입력 및 실시간 변환 */}
          <div className="space-y-1.5">
            <input
              type="text"
              value={rawInput}
              onChange={(e) => updateRaw(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter" && draft) {
                  e.preventDefault();
                  void deliverText(draft, "insert");
                }
              }}
              placeholder={activeTab.placeholder}
              aria-label="로마자 음가 입력"
              className="w-full px-2 py-1 rounded border border-slate-300 text-xs focus:outline-none focus:border-[#1b3c73]"
            />

            <div className="flex items-center gap-1.5">
              <input
                type="text"
                dir={lang === "hebrew" ? "rtl" : "ltr"}
                value={draft}
                onChange={(e) => setDraft(e.target.value)}
                aria-label="변환된 원어 미리보기"
                placeholder="변환 결과 (직접 편집 가능)"
                className="flex-1 px-2 py-1.5 rounded border border-blue-200 bg-blue-50/40 text-sm font-serif text-slate-900 focus:outline-none focus:border-[#1b3c73]"
              />
              <button
                type="button"
                disabled={!draft || disabled}
                onClick={() => void deliverText(draft, "insert")}
                className="px-2 py-1.5 rounded bg-[#1b3c73] hover:bg-[#142d57] text-white text-[11px] font-semibold inline-flex items-center gap-1 disabled:opacity-40 shrink-0"
                title="현재 커서 위치에 삽입"
              >
                <Plus className="w-3 h-3" />
                삽입
              </button>
              <button
                type="button"
                disabled={!draft}
                onClick={() => void deliverText(draft, "copy")}
                className="px-2 py-1.5 rounded border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-[11px] font-medium inline-flex items-center gap-1 disabled:opacity-40 shrink-0"
                title="클립보드에 복사"
              >
                <Copy className="w-3 h-3" />
                복사
              </button>
            </div>

            {lang === "hebrew" && (
              <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={isolateRtl}
                  onChange={(e) => setIsolateRtl(e.target.checked)}
                  className="rounded border-slate-300"
                />
                한글 문장 내 히브리어 방향 격리(RLI/PDI) 적용
              </label>
            )}
          </div>

          {/* 가상 문자 패드 */}
          <div className="space-y-1">
            <div className="text-[10px] font-semibold text-slate-500">문자 패드</div>
            <div className="flex flex-wrap gap-1">
              {primaryKeys.map((k) => (
                <button
                  key={k.char + k.label}
                  type="button"
                  onClick={() => appendKey(k)}
                  title={k.hint ? `${k.label} (${k.hint})` : k.label}
                  className="min-w-[26px] h-[26px] px-1 rounded border border-slate-200 bg-white hover:bg-[#e8f0fe] hover:border-[#1b3c73]/50 text-sm font-serif leading-none flex items-center justify-center"
                >
                  {k.label}
                </button>
              ))}
            </div>
          </div>

          {/* 보조 부호 / 니쿠드 / 쐐기문자 */}
          <div className="space-y-1">
            <div className="text-[10px] font-semibold text-slate-500">{secondaryTitle}</div>
            <div className="flex flex-wrap gap-1">
              {secondaryKeys.map((k) => (
                <button
                  key={k.char + (k.hint ?? "")}
                  type="button"
                  onClick={() => appendKey(k)}
                  title={k.hint ?? k.label}
                  className="min-w-[28px] h-[26px] px-1.5 rounded border border-slate-200 bg-slate-50 hover:bg-[#e8f0fe] hover:border-[#1b3c73]/50 text-sm font-serif leading-none flex items-center justify-center"
                >
                  {k.label}
                </button>
              ))}
            </div>
          </div>

          {/* 빈출 성경 원어 프리셋 */}
          <div className="space-y-1 pt-1 border-t border-slate-100">
            <div className="text-[10px] font-semibold text-slate-500">빈출 성경 원어 (클릭하여 바로 삽입)</div>
            <div className="flex flex-wrap gap-1 max-h-24 overflow-y-auto">
              {BIBLICAL_PRESETS[lang].map((p) => (
                <button
                  key={p.text}
                  type="button"
                  onClick={() => {
                    setDraft(p.text);
                    void deliverText(p.text, "insert");
                  }}
                  title={`${p.reading} — ${p.meaning}`}
                  className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-[#e8f0fe] hover:border-[#1b3c73]/40 inline-flex items-center gap-1 text-[11px]"
                >
                  <span className="font-serif text-xs text-[#1b3c73] font-semibold">{p.text}</span>
                  <span className="text-slate-500">{p.meaning}</span>
                </button>
              ))}
            </div>
          </div>

          {feedback && (
            <div className="px-2 py-1 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] flex items-center gap-1">
              <Check className="w-3 h-3 shrink-0" />
              <span className="truncate">{feedback}</span>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
