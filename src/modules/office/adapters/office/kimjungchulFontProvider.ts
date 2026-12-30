/**
 * BetterOffice DOCX WASM 레이아웃/커서 측정 엔진에 김정철서체(OTF) 실제 바이트를 공급하는
 * BundledFontProvider 래퍼.
 *
 * - 브라우저가 이미 CSS(@font-face)로 등록한 김정철서체 URL을 동적으로 탐색해 fetch하므로
 *   개발 서버(Vite), Cloudflare Pages(해시 경로), 데스크톱(./assets/), npm 패키지(./fonts/)
 *   모든 배포 형태에서 동작하며 JS 번들에 폰트가 인라인되지 않는다.
 * - Rust/WASM 엔진이 김정철서체의 정확한 글리프 폭(advance width)으로 측정하므로
 *   한글 IME 조합 글자와 커서 위치가 본문 텍스트와 정확히 일치한다.
 */
import type { BundledFontProvider } from "@betteroffice/docx-react";

type KimjungchulKey = "gothic" | "myungjo" | "script";

function normalizeKimjungchulFamily(family: string): KimjungchulKey | null {
  const key = family.trim().toLowerCase().replace(/[\s"']/g, "");
  if (key === "kimjungchulgothic" || key === "김정철고딕") return "gothic";
  if (key === "kimjungchulmyungjo" || key === "김정철명조") return "myungjo";
  if (key === "kimjungchulscript" || key === "김정철손글씨") return "script";
  return null;
}

function findFontFaceUrl(familyKey: KimjungchulKey, bold: boolean): string | null {
  if (typeof document === "undefined") return null;
  const targetNames: Record<KimjungchulKey, string[]> = {
    gothic: ["kimjungchulgothic", "김정철고딕"],
    myungjo: ["kimjungchulmyungjo", "김정철명조"],
    script: ["kimjungchulscript", "김정철손글씨"],
  };
  const wanted = targetNames[familyKey];
  let fallbackUrl: string | null = null;

  for (const sheet of Array.from(document.styleSheets)) {
    let rules: CSSRuleList;
    try {
      rules = sheet.cssRules;
    } catch {
      continue;
    }
    for (const rule of Array.from(rules)) {
      if (rule.type !== CSSRule.FONT_FACE_RULE) continue;
      const style = (rule as CSSFontFaceRule).style;
      const rawFamily = style.getPropertyValue("font-family").trim().toLowerCase().replace(/["']/g, "");
      if (!wanted.includes(rawFamily)) continue;

      const src = style.getPropertyValue("src");
      const match = src.match(/url\(\s*["']?([^"')]+)["']?\s*\)/i);
      if (!match?.[1]) continue;
      const resolvedUrl = new URL(match[1], sheet.href || window.location.href).href;

      const weight = style.getPropertyValue("font-weight").trim();
      const isBoldRule = weight.includes("600") || weight.includes("700") || weight === "bold";
      const isRegularRule = !weight || weight.includes("400") || weight === "normal";

      if (bold && isBoldRule) return resolvedUrl;
      if (!bold && isRegularRule) return resolvedUrl;
      if (!fallbackUrl) fallbackUrl = resolvedUrl;
    }
  }
  return fallbackUrl;
}

const fontBytesCache = new Map<string, Promise<ArrayBuffer>>();

function fetchFontBytesCached(url: string): Promise<ArrayBuffer> {
  let pending = fontBytesCache.get(url);
  if (!pending) {
    pending = fetch(url).then(async (res) => {
      if (!res.ok) throw new Error(`폰트 로드 실패 (${res.status}): ${url}`);
      const contentType = (res.headers.get("content-type") ?? "").toLowerCase();
      if (contentType.includes("text/html")) {
        throw new Error(`폰트 경로가 HTML을 반환했습니다: ${url}`);
      }
      const buf = await res.arrayBuffer();
      const head = new Uint8Array(buf, 0, Math.min(buf.byteLength, 4));
      const isValidFont =
        head.length === 4 &&
        ((head[0] === 0x4f && head[1] === 0x54 && head[2] === 0x54 && head[3] === 0x4f) || // OTTO (OTF)
          (head[0] === 0x00 && head[1] === 0x01 && head[2] === 0x00 && head[3] === 0x00) || // TTF
          (head[0] === 0x74 && head[1] === 0x72 && head[2] === 0x75 && head[3] === 0x65) || // true (TTF)
          (head[0] === 0x74 && head[1] === 0x74 && head[2] === 0x63 && head[3] === 0x66)); // ttcf (TTC)
      if (!isValidFont) {
        throw new Error(`유효한 폰트 바이너리가 아닙니다: ${url}`);
      }
      return buf;
    });
    fontBytesCache.set(url, pending);
    pending.catch(() => fontBytesCache.delete(url));
  }
  return pending.then((buf) => buf.slice(0));
}

export async function loadKimjungchulFontBytes(
  familyKey: KimjungchulKey,
  bold: boolean,
): Promise<Uint8Array | null> {
  const url = findFontFaceUrl(familyKey, bold);
  if (!url) return null;
  try {
    const buf = await fetchFontBytesCached(url);
    return new Uint8Array(buf);
  } catch {
    return null;
  }
}

export async function createKimjungchulMeasurementProvider(): Promise<BundledFontProvider | undefined> {
  let base: BundledFontProvider | undefined;
  try {
    const layoutMod = await import("@betteroffice/docx/layout");
    base = await layoutMod.resolveDefaultFontProvider();
  } catch {
    base = undefined;
  }

  const resolveKimjungchul = (family: string, bold: boolean): (() => Promise<ArrayBuffer>) | undefined => {
    const key = normalizeKimjungchulFamily(family);
    if (!key) return undefined;
    const url = findFontFaceUrl(key, bold);
    if (!url) return undefined;
    return () => fetchFontBytesCached(url);
  };

  return {
    resolveBaseLatin: base?.resolveBaseLatin?.bind(base),
    resolve(family, bold, italic) {
      return resolveKimjungchul(family, bold) ?? base?.resolve(family, bold, italic);
    },
    resolveFamily(family, bold, italic) {
      return resolveKimjungchul(family, bold) ?? base?.resolveFamily?.(family, bold, italic);
    },
    resolveScriptFallback(script, bold, italic, family) {
      // Word 테마가 영문/일본어 글꼴로 해석될 때 본문과 제목의 한글 측정값을 일치시킨다.
      // 원본 글꼴 지정은 유지하고 엔진이 한국어 대체 글꼴을 요청할 때만 적용한다.
      if (script === "cjk-kr") {
        const name = family ?? "";
        const serif = /Cambria|Times New Roman|Batang|바탕|명조|Mincho|明朝|^Serif$|Noto Serif/i.test(name);
        const local = resolveKimjungchul(normalizeKimjungchulFamily(name) ? name :
          serif ? "KimjungchulMyungjo" : "KimjungchulGothic", bold);
        if (local) return async () => {
          try {
            return await local();
          } catch (error) {
            const fallback = base?.resolveScriptFallback?.(script, bold, italic, family);
            if (!fallback) throw error;
            return fallback();
          }
        };
      }
      return base?.resolveScriptFallback?.(script, bold, italic, family);
    },
    resolveGlyphFallback: base?.resolveGlyphFallback?.bind(base),
    resolveLastResort: base?.resolveLastResort?.bind(base),
  };
}
