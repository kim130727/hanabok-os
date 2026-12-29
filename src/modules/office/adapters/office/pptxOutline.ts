/**
 * PPTX 슬라이드 개요 추출기 (PPTX-249 개요 보기 · PPTX-250 전체 텍스트 검색).
 * 외부 의존성 없이 Web Standard `DecompressionStream("deflate-raw")` (Node 20 zlib 폴백)로
 * `ppt/slides/slide*.xml`에서 슬라이드별 제목·본문 텍스트를 추출한다.
 */

export interface PptxSlideOutlineItem {
  slideNumber: number;
  partName: string;
  title: string;
  texts: string[];
}

function decodeXmlEntities(str: string): string {
  return str
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

async function inflateRawBytes(compressed: Uint8Array): Promise<Uint8Array> {
  try {
    const ds = new DecompressionStream("deflate-raw");
    const writer = ds.writable.getWriter();
    const copy = new Uint8Array(compressed.byteLength);
    copy.set(compressed);
    await writer.write(copy);
    await writer.close();
    const reader = ds.readable.getReader();
    const chunks: Uint8Array[] = [];
    let total = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value);
      total += value.byteLength;
    }
    const out = new Uint8Array(total);
    let offset = 0;
    for (const c of chunks) {
      out.set(c, offset);
      offset += c.byteLength;
    }
    return out;
  } catch {
    const zlibName = "node:" + "zlib";
    const zlib = (await import(/* @vite-ignore */ zlibName)) as {
      inflateRawSync(buf: Uint8Array): Uint8Array;
    };
    return new Uint8Array(zlib.inflateRawSync(compressed));
  }
}

export function extractSlideTextsFromXml(slideXml: string): string[] {
  const paragraphs: string[] = [];
  const pRegex = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
  let pm: RegExpExecArray | null;
  while ((pm = pRegex.exec(slideXml)) !== null) {
    const tRegex = /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g;
    const runs: string[] = [];
    let tm: RegExpExecArray | null;
    while ((tm = tRegex.exec(pm[1])) !== null) {
      runs.push(decodeXmlEntities(tm[1]));
    }
    const line = runs.join("").trim();
    if (line.length > 0) paragraphs.push(line);
  }
  return paragraphs;
}

export async function extractPptxOutline(pptxBytes: Uint8Array): Promise<PptxSlideOutlineItem[]> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");

  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return [];

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  const slideEntries: Array<{ num: number; name: string; method: number; compSize: number; lfhOffset: number }> = [];

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    const m = name.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
    if (m) {
      slideEntries.push({ num: Number(m[1]), name, method, compSize, lfhOffset });
    }
  }

  slideEntries.sort((a, b) => a.num - b.num);
  const outline: PptxSlideOutlineItem[] = [];

  for (const entry of slideEntries) {
    const lfhNameLen = view.getUint16(entry.lfhOffset + 26, true);
    const lfhExtraLen = view.getUint16(entry.lfhOffset + 28, true);
    const dataStart = entry.lfhOffset + 30 + lfhNameLen + lfhExtraLen;
    const raw = pptxBytes.subarray(dataStart, dataStart + entry.compSize);
    const xmlBytes = entry.method === 0 ? raw : await inflateRawBytes(raw);
    const texts = extractSlideTextsFromXml(decoder.decode(xmlBytes));
    outline.push({
      slideNumber: entry.num,
      partName: entry.name,
      title: texts[0] ?? `(제목 없음 - 슬라이드 ${entry.num})`,
      texts,
    });
  }

  return outline;
}

/**
 * 슬라이드 개요와 발표자 노트(ppt/notesSlides/notesSlide*.xml)를 합쳐
 * 발표 대본 Markdown으로 내보낸다 (PPTX-235).
 */
export async function exportPptxOutlineScript(pptxBytes: Uint8Array): Promise<string> {
  const outline = await extractPptxOutline(pptxBytes);
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");

  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }

  const notesByNum = new Map<number, string>();
  if (eocd >= 0) {
    const totalEntries = view.getUint16(eocd + 10, true);
    let offset = view.getUint32(eocd + 16, true);
    for (let i = 0; i < totalEntries; i++) {
      if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
      const method = view.getUint16(offset + 10, true);
      const compSize = view.getUint32(offset + 20, true);
      const nameLen = view.getUint16(offset + 28, true);
      const extraLen = view.getUint16(offset + 30, true);
      const commentLen = view.getUint16(offset + 32, true);
      const lfhOffset = view.getUint32(offset + 42, true);
      const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
      offset += 46 + nameLen + extraLen + commentLen;

      const m = name.match(/^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i);
      if (m) {
        const lfhNameLen = view.getUint16(lfhOffset + 26, true);
        const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
        const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
        const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
        const xmlBytes = method === 0 ? raw : await inflateRawBytes(raw);
        const noteLines = extractSlideTextsFromXml(decoder.decode(xmlBytes)).filter(
          (l) => !/^\d+$/.test(l),
        );
        if (noteLines.length > 0) notesByNum.set(Number(m[1]), noteLines.join("\n"));
      }
    }
  }

  const sections = outline.map((item) => {
    const lines = [`## 슬라이드 ${item.slideNumber}: ${item.title}`];
    if (item.texts.length > 1) {
      lines.push("", ...item.texts.slice(1).map((t) => `- ${t}`));
    }
    const note = notesByNum.get(item.slideNumber);
    if (note) {
      lines.push("", `> 발표자 노트: ${note}`);
    }
    return lines.join("\n");
  });

  return sections.join("\n\n") + "\n";
}

/**
 * 사용자 입력 슬라이드 범위 문자열(예: "1-3, 5")을 0-based 오름차순 고유 인덱스 배열로 변환한다 (PPTX-242).
 * 빈 문자열이면 전체 슬라이드 [0..totalSlides-1]을 반환한다.
 */
export function parseSlideRange(rangeText: string, totalSlides: number): number[] {
  const max = Math.max(0, Math.floor(totalSlides));
  if (max === 0) return [];
  const trimmed = rangeText.trim();
  if (!trimmed) {
    return Array.from({ length: max }, (_, i) => i);
  }
  const indices = new Set<number>();
  for (const token of trimmed.split(",")) {
    const part = token.trim();
    if (!part) continue;
    const rangeMatch = part.match(/^(\d+)\s*-\s*(\d+)$/);
    if (rangeMatch) {
      const start = Math.max(1, Math.min(max, Number(rangeMatch[1])));
      const end = Math.max(1, Math.min(max, Number(rangeMatch[2])));
      const lo = Math.min(start, end);
      const hi = Math.max(start, end);
      for (let n = lo; n <= hi; n++) indices.add(n - 1);
    } else if (/^\d+$/.test(part)) {
      const n = Number(part);
      if (n >= 1 && n <= max) indices.add(n - 1);
    }
  }
  return [...indices].sort((a, b) => a - b);
}

export interface PptxAltTextIssue {
  slideNumber: number;
  name: string;
}

export interface PptxAltTextAudit {
  totalImages: number;
  missingAltCount: number;
  issues: PptxAltTextIssue[];
}

/**
 * 슬라이드 내 그림(<p:pic>) 개체의 대체 텍스트(descr 속성) 누락 여부를 검사한다 (PPTX-248).
 */
export async function auditPptxAltText(pptxBytes: Uint8Array): Promise<PptxAltTextAudit> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");

  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return { totalImages: 0, missingAltCount: 0, issues: [] };

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  let totalImages = 0;
  const issues: PptxAltTextIssue[] = [];

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    const m = name.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
    if (!m) continue;
    const slideNumber = Number(m[1]);
    const lfhNameLen = view.getUint16(lfhOffset + 26, true);
    const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
    const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
    const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
    const xmlBytes = method === 0 ? raw : await inflateRawBytes(raw);
    const xml = decoder.decode(xmlBytes);

    const picRegex = /<p:pic\b[^>]*>([\s\S]*?)<\/p:pic>/g;
    let pm: RegExpExecArray | null;
    while ((pm = picRegex.exec(xml)) !== null) {
      totalImages++;
      const cNvPr = pm[1].match(/<p:cNvPr\b([^>]*?)\/?>/)?.[1] ?? "";
      const objName = cNvPr.match(/\bname="([^"]*)"/)?.[1] ?? "그림";
      const descr = cNvPr.match(/\bdescr="([^"]*)"/)?.[1]?.trim() ?? "";
      if (!descr) {
        issues.push({ slideNumber, name: decodeXmlEntities(objName) });
      }
    }
  }

  issues.sort((a, b) => a.slideNumber - b.slideNumber);
  return { totalImages, missingAltCount: issues.length, issues };
}

export interface PptxSlideDimensions {
  widthEmu: number;
  heightEmu: number;
  aspectLabel: "16:9" | "4:3" | "사용자 지정";
}

/**
 * `ppt/presentation.xml`의 `<p:sldSz cx="..." cy="..."/>`를 파싱해 슬라이드 비율을 판별한다 (PPTX-012/013).
 */
export async function extractPptxSlideDimensions(pptxBytes: Uint8Array): Promise<PptxSlideDimensions> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");
  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return { widthEmu: 12192000, heightEmu: 6858000, aspectLabel: "16:9" };

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    if (name === "ppt/presentation.xml") {
      const lfhNameLen = view.getUint16(lfhOffset + 26, true);
      const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
      const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
      const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
      const xmlBytes = method === 0 ? raw : await inflateRawBytes(raw);
      const xml = decoder.decode(xmlBytes);
      const szMatch = xml.match(/<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/)
        ?? xml.match(/<p:sldSz\b[^>]*\bcy="(\d+)"[^>]*\bcx="(\d+)"/);
      if (szMatch) {
        const isReversed = /<p:sldSz\b[^>]*\bcy=/.test(szMatch[0]) && szMatch[0].indexOf("cy=") < szMatch[0].indexOf("cx=");
        const widthEmu = Number(isReversed ? szMatch[2] : szMatch[1]);
        const heightEmu = Number(isReversed ? szMatch[1] : szMatch[2]);
        const ratio = heightEmu > 0 ? widthEmu / heightEmu : 16 / 9;
        const aspectLabel: PptxSlideDimensions["aspectLabel"] =
          Math.abs(ratio - 16 / 9) < 0.08 ? "16:9" : Math.abs(ratio - 4 / 3) < 0.08 ? "4:3" : "사용자 지정";
        return { widthEmu, heightEmu, aspectLabel };
      }
    }
  }
  return { widthEmu: 12192000, heightEmu: 6858000, aspectLabel: "16:9" };
}

export interface PptxDeckStats {
  slideCount: number;
  totalWords: number;
  estimatedMinutes: number;
  aspectLabel: PptxSlideDimensions["aspectLabel"];
}

/**
 * 슬라이드 전체 단어 수, 화면 비율(16:9/4:3) 및 발표 예상 시간(분)을 계산한다.
 */
export async function computePptxDeckStats(pptxBytes: Uint8Array): Promise<PptxDeckStats> {
  const [outline, dims] = await Promise.all([
    extractPptxOutline(pptxBytes),
    extractPptxSlideDimensions(pptxBytes),
  ]);
  let totalWords = 0;
  for (const item of outline) {
    for (const t of item.texts) {
      totalWords += t.trim().split(/\s+/).filter(Boolean).length;
    }
  }
  const estimatedMinutes = outline.length === 0 ? 0 : Math.max(outline.length, Math.ceil(totalWords / 120));
  return { slideCount: outline.length, totalWords, estimatedMinutes, aspectLabel: dims.aspectLabel };
}

export interface PptxThemeSummary {
  backgroundColors: string[];
  fonts: string[];
}

/**
 * 슬라이드 XML에서 배경색(`<p:bg>...<a:srgbClr val="..."/>`)과 사용 글꼴(`typeface="..."`)을 추출한다 (PPTX-111).
 */
export async function extractPptxThemeSummary(pptxBytes: Uint8Array): Promise<PptxThemeSummary> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");
  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return { backgroundColors: [], fonts: [] };

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  const bgSet = new Set<string>();
  const fontSet = new Set<string>();

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    if (!/^ppt\/slides\/slide\d+\.xml$/i.test(name)) continue;
    const lfhNameLen = view.getUint16(lfhOffset + 26, true);
    const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
    const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
    const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
    const xmlBytes = method === 0 ? raw : await inflateRawBytes(raw);
    const xml = decoder.decode(xmlBytes);

    const bgBlock = xml.match(/<p:bg\b[^>]*>([\s\S]*?)<\/p:bg>/)?.[1];
    if (bgBlock) {
      const clr = bgBlock.match(/<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/)?.[1];
      if (clr) bgSet.add(`#${clr.toUpperCase()}`);
    }
    const fontRegex = /\btypeface="([^"]+)"/g;
    let fm: RegExpExecArray | null;
    while ((fm = fontRegex.exec(xml)) !== null) {
      const f = fm[1].trim();
      if (f && !f.startsWith("+")) fontSet.add(f);
    }
  }

  return { backgroundColors: [...bgSet], fonts: [...fontSet] };
}

/**
 * 슬라이드쇼 발표자 도구 경과 시간을 `MM:SS` 또는 `H:MM:SS` 형식으로 포맷한다 (PPTX-221).
 */
export function formatSlideshowTimer(totalSeconds: number): string {
  const safe = Math.max(0, Math.floor(totalSeconds));
  const h = Math.floor(safe / 3600);
  const m = Math.floor((safe % 3600) / 60);
  const s = safe % 60;
  if (h > 0) {
    return `${h}:${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
  }
  return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

/**
 * 슬라이드쇼 숫자 점프 입력(1-based 문자열)을 안전한 0-based 슬라이드 인덱스로 해석한다 (PPTX-221).
 */
export function resolveSlideshowTargetIndex(
  input: string,
  totalSlides: number,
  currentIndex: number,
): number {
  if (totalSlides <= 0) return 0;
  const parsed = Number.parseInt(input.trim(), 10);
  if (!Number.isFinite(parsed) || parsed < 1) {
    return Math.max(0, Math.min(totalSlides - 1, currentIndex));
  }
  return Math.max(0, Math.min(totalSlides - 1, parsed - 1));
}

export interface PptxHyperlinkItem {
  slideNumber: number;
  rId: string;
  target: string;
}

/**
 * 슬라이드 내 하이퍼링크(`a:hlinkClick r:id="..."`)와 `.rels` 대상을 매칭해 추출한다 (PPTX-181).
 */
export async function extractPptxHyperlinks(pptxBytes: Uint8Array): Promise<PptxHyperlinkItem[]> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");
  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return [];

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  const slides = new Map<number, string>();
  const rels = new Map<number, Map<string, string>>();

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    const sm = name.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
    const rm = name.match(/^ppt\/slides\/_rels\/slide(\d+)\.xml\.rels$/i);
    if (!sm && !rm) continue;

    const lfhNameLen = view.getUint16(lfhOffset + 26, true);
    const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
    const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
    const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
    const xml = decoder.decode(method === 0 ? raw : await inflateRawBytes(raw));

    if (sm) {
      slides.set(Number(sm[1]), xml);
    } else if (rm) {
      const map = new Map<string, string>();
      const relRegex = /<Relationship\b[^>]*\bId="([^"]+)"[^>]*\bTarget="([^"]+)"/g;
      let m: RegExpExecArray | null;
      while ((m = relRegex.exec(xml)) !== null) {
        map.set(m[1], decodeXmlEntities(m[2]));
      }
      rels.set(Number(rm[1]), map);
    }
  }

  const out: PptxHyperlinkItem[] = [];
  for (const [slideNumber, xml] of [...slides.entries()].sort((a, b) => a[0] - b[0])) {
    const rMap = rels.get(slideNumber);
    const linkRegex = /<a:hlinkClick\b[^>]*\br:id="([^"]+)"/g;
    let lm: RegExpExecArray | null;
    while ((lm = linkRegex.exec(xml)) !== null) {
      const rId = lm[1];
      out.push({ slideNumber, rId, target: rMap?.get(rId) ?? rId });
    }
  }
  return out;
}

export interface SlideBoxRect {
  id: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

export type SlideAlignMode =
  | "alignLeft"
  | "alignCenterX"
  | "alignRight"
  | "alignTop"
  | "alignMiddleY"
  | "alignBottom"
  | "distributeHorizontal"
  | "distributeVertical";

/**
 * 슬라이드 다중 개체 정렬·균등 배분 및 격자 스냅 좌표를 계산한다 (PPTX-031).
 */
export function alignAndDistributeBoxes(
  boxes: readonly SlideBoxRect[],
  mode: SlideAlignMode,
  snapGrid = 0,
): SlideBoxRect[] {
  if (boxes.length === 0) return [];
  const snap = (v: number) => (snapGrid > 0 ? Math.round(v / snapGrid) * snapGrid : Math.round(v * 100) / 100);
  const cloned = boxes.map((b) => ({ ...b }));

  if (mode === "alignLeft") {
    const minX = Math.min(...cloned.map((b) => b.x));
    return cloned.map((b) => ({ ...b, x: snap(minX) }));
  }
  if (mode === "alignRight") {
    const maxR = Math.max(...cloned.map((b) => b.x + b.w));
    return cloned.map((b) => ({ ...b, x: snap(maxR - b.w) }));
  }
  if (mode === "alignCenterX") {
    const minX = Math.min(...cloned.map((b) => b.x));
    const maxR = Math.max(...cloned.map((b) => b.x + b.w));
    const mid = (minX + maxR) / 2;
    return cloned.map((b) => ({ ...b, x: snap(mid - b.w / 2) }));
  }
  if (mode === "alignTop") {
    const minY = Math.min(...cloned.map((b) => b.y));
    return cloned.map((b) => ({ ...b, y: snap(minY) }));
  }
  if (mode === "alignBottom") {
    const maxB = Math.max(...cloned.map((b) => b.y + b.h));
    return cloned.map((b) => ({ ...b, y: snap(maxB - b.h) }));
  }
  if (mode === "alignMiddleY") {
    const minY = Math.min(...cloned.map((b) => b.y));
    const maxB = Math.max(...cloned.map((b) => b.y + b.h));
    const mid = (minY + maxB) / 2;
    return cloned.map((b) => ({ ...b, y: snap(mid - b.h / 2) }));
  }
  if (mode === "distributeHorizontal" && cloned.length >= 3) {
    const sorted = [...cloned].sort((a, b) => a.x - b.x);
    const left = sorted[0].x;
    const right = sorted[sorted.length - 1].x + sorted[sorted.length - 1].w;
    const totalW = sorted.reduce((acc, b) => acc + b.w, 0);
    const gap = (right - left - totalW) / (sorted.length - 1);
    let cursor = left;
    const byId = new Map<string, number>();
    for (const b of sorted) {
      byId.set(b.id, snap(cursor));
      cursor += b.w + gap;
    }
    return cloned.map((b) => ({ ...b, x: byId.get(b.id) ?? b.x }));
  }
  if (mode === "distributeVertical" && cloned.length >= 3) {
    const sorted = [...cloned].sort((a, b) => a.y - b.y);
    const top = sorted[0].y;
    const bottom = sorted[sorted.length - 1].y + sorted[sorted.length - 1].h;
    const totalH = sorted.reduce((acc, b) => acc + b.h, 0);
    const gap = (bottom - top - totalH) / (sorted.length - 1);
    let cursor = top;
    const byId = new Map<string, number>();
    for (const b of sorted) {
      byId.set(b.id, snap(cursor));
      cursor += b.h + gap;
    }
    return cloned.map((b) => ({ ...b, y: byId.get(b.id) ?? b.y }));
  }
  return cloned.map((b) => ({ ...b, x: snap(b.x), y: snap(b.y) }));
}

export interface PptxMotionAudit {
  transitionSlideCount: number;
  animatedSlideCount: number;
}

/**
 * PPTX 슬라이드의 화면 전환(`<p:transition>`) 및 애니메이션(`<p:timing>`) 보존 여부를 감사한다 (PPTX-191/201/211).
 */
export async function auditPptxTransitionsAndAnimations(pptxBytes: Uint8Array): Promise<PptxMotionAudit> {
  const view = new DataView(pptxBytes.buffer, pptxBytes.byteOffset, pptxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");
  const minOff = Math.max(0, pptxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = pptxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return { transitionSlideCount: 0, animatedSlideCount: 0 };

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);
  let transitionSlideCount = 0;
  let animatedSlideCount = 0;

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > pptxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(pptxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    if (!/^ppt\/slides\/slide\d+\.xml$/i.test(name)) continue;
    const lfhNameLen = view.getUint16(lfhOffset + 26, true);
    const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
    const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
    const raw = pptxBytes.subarray(dataStart, dataStart + compSize);
    const xml = decoder.decode(method === 0 ? raw : await inflateRawBytes(raw));
    if (/<p:transition\b/.test(xml)) transitionSlideCount++;
    if (/<p:timing\b/.test(xml)) animatedSlideCount++;
  }
  return { transitionSlideCount, animatedSlideCount };
}
