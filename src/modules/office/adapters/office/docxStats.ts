/**
 * DOCX 문서 통계 추출기 (DOCX-246 단어 수 · DOCX-247 문자 수).
 * 외부 의존성 없이 Web Standard `DecompressionStream("deflate-raw")`로
 * `.docx` ZIP 내부의 `word/document.xml`을 읽어 문단·단어·문자 수를 계산한다.
 */

export interface DocxTextStats {
  paragraphs: number;
  words: number;
  charsWithSpaces: number;
  charsWithoutSpaces: number;
}

const segmenter = typeof Intl.Segmenter === "function"
  ? new Intl.Segmenter("ko", {granularity:"grapheme"}) : null;

export function docxDeletionRange(text: string, start: number, end: number, backward: boolean) {
  if (!segmenter || !Number.isInteger(start) || !Number.isInteger(end) ||
      start < 0 || end < start || end > text.length) return null;
  const segments = segmenter.segment(text);
  const point = start === end && backward ? start - 1 : start;
  const first = segments.containing(point);
  const last = start === end ? first : segments.containing(end - 1);
  if (!first || !last) return null;
  const from = first.index, to = last.index + last.segment.length;
  // Keep ordinary deletion and already aligned selections on the native path.
  if (start === end ? to - from === 1 : from === start && to === end) return null;
  return {from, to};
}

function paragraphText(body: string): string {
  const runs: string[] = [];
  // Paragraph tab-stop definitions are not body tab characters.
  const content = body.replace(/<w:pPr\b(?![^>]*\/>)[^>]*>[\s\S]*?<\/w:pPr>/g, "");
  for (const match of content.matchAll(/<w:t\b(?![^>]*\/>)[^>]*>([\s\S]*?)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>/g)) {
    runs.push(match[2] ? match[2] === "tab" ? "\t" : "\n" : decodeXmlEntities(match[1]));
  }
  return runs.join("");
}

function decodeXmlEntities(str: string): string {
  const named: Record<string,string> = {lt:"<",gt:">",quot:'"',apos:"'",amp:"&"};
  return str.replace(/&(lt|gt|quot|apos|amp|#x[\da-fA-F]+|#\d+);/g, (entity, key: string) => {
    if (!key.startsWith("#")) return named[key];
    const value = Number(key.startsWith("#x") ? "0" + key.slice(1) : key.slice(1));
    return value > 0x10ffff || (value >= 0xd800 && value <= 0xdfff) ? entity : String.fromCodePoint(value);
  });
}

export function computeDocxStatsFromXml(documentXml: string): DocxTextStats {
  const paragraphs: string[] = [];
  for (const p of documentXml.matchAll(/<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/g)) {
    const text = paragraphText(p[1] ?? "");
    if (text.length > 0) paragraphs.push(text);
  }

  const joined = paragraphs.join("\n");
  let charsWithSpaces = 0, charsWithoutSpaces = 0;
  for (const item of segmenter?.segment(joined) ?? joined) {
    const glyph = typeof item === "string" ? item : item.segment;
    if (!/^[\r\n]+$/.test(glyph)) charsWithSpaces++;
    if (!/^\s+$/.test(glyph)) charsWithoutSpaces++;
  }
  const trimmed = joined.trim();
  const words = trimmed.length === 0 ? 0 : trimmed.split(/\s+/).filter(Boolean).length;

  return {
    paragraphs: paragraphs.length,
    words,
    charsWithSpaces,
    charsWithoutSpaces,
  };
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
    // Node.js 20.x fallback where DecompressionStream('deflate-raw') is not yet enabled
    const zlibName = "node:" + "zlib";
    const zlib = (await import(/* @vite-ignore */ zlibName)) as {
      inflateRawSync(buf: Uint8Array): Uint8Array;
    };
    return new Uint8Array(zlib.inflateRawSync(compressed));
  }
}

export function extractMarkdownFromDocxXml(documentXml: string): string {
  const lines: string[] = [];
  const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
  let pm: RegExpExecArray | null;
  while ((pm = pRegex.exec(documentXml)) !== null) {
    const body = pm[1];
    const text = paragraphText(body).trim();
    if (!text) continue;
    const styleMatch = body.match(/w:pStyle\s+w:val="([^"]+)"/);
    const style = styleMatch?.[1] ?? "";
    if (/Heading1/i.test(style)) lines.push(`# ${text}`);
    else if (/Heading2/i.test(style)) lines.push(`## ${text}`);
    else if (/Heading3/i.test(style)) lines.push(`### ${text}`);
    else if (/<w:numPr\b/.test(body)) lines.push(`- ${text}`);
    else lines.push(text);
  }
  return lines.join("\n\n") + "\n";
}

async function readDocumentXmlFromZip(docxBytes: Uint8Array): Promise<string | null> {
  const view = new DataView(docxBytes.buffer, docxBytes.byteOffset, docxBytes.byteLength);
  const decoder = new TextDecoder("utf-8");

  const minOff = Math.max(0, docxBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = docxBytes.byteLength - 22; i >= minOff; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return null;

  const totalEntries = view.getUint16(eocd + 10, true);
  let offset = view.getUint32(eocd + 16, true);

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > docxBytes.byteLength || view.getUint32(offset, true) !== 0x02014b50) break;
    const method = view.getUint16(offset + 10, true);
    const compSize = view.getUint32(offset + 20, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const lfhOffset = view.getUint32(offset + 42, true);

    const name = decoder.decode(docxBytes.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;

    if (name === "word/document.xml") {
      const lfhNameLen = view.getUint16(lfhOffset + 26, true);
      const lfhExtraLen = view.getUint16(lfhOffset + 28, true);
      const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
      const raw = docxBytes.subarray(dataStart, dataStart + compSize);
      const xmlBytes = method === 0 ? raw : await inflateRawBytes(raw);
      return decoder.decode(xmlBytes);
    }
  }
  return null;
}

/**
 * `.docx` 바이너리에서 `word/document.xml`을 추출해 통계를 계산한다.
 */
export async function computeDocxTextStats(docxBytes: Uint8Array): Promise<DocxTextStats> {
  const xml = await readDocumentXmlFromZip(docxBytes);
  if (!xml) return { paragraphs: 0, words: 0, charsWithSpaces: 0, charsWithoutSpaces: 0 };
  return computeDocxStatsFromXml(xml);
}

/**
 * `.docx` 바이너리를 Markdown 텍스트로 변환한다.
 */
export async function exportDocxToMarkdown(docxBytes: Uint8Array): Promise<string> {
  const xml = await readDocumentXmlFromZip(docxBytes);
  return xml ? extractMarkdownFromDocxXml(xml) : "";
}

/**
 * `.docx` 바이너리를 순수 텍스트(.txt)로 추출한다.
 */
export async function exportDocxToPlainText(docxBytes: Uint8Array): Promise<string> {
  const xml = await readDocumentXmlFromZip(docxBytes);
  if (!xml) return "";
  const lines: string[] = [];
  for (const p of xml.matchAll(/<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/g)) {
    lines.push(paragraphText(p[1] ?? ""));
  }
  return lines.join("\n") + "\n";
}

export interface DocxHeadingItem {
  level: 1 | 2 | 3;
  text: string;
}

/**
 * DOCX 본문에서 Heading1~3 제목 개요 트리를 추출한다 (DOCX-166).
 */
export async function extractDocxHeadings(docxBytes: Uint8Array): Promise<DocxHeadingItem[]> {
  const xml = await readDocumentXmlFromZip(docxBytes);
  if (!xml) return [];
  const headings: DocxHeadingItem[] = [];
  const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
  let pm: RegExpExecArray | null;
  while ((pm = pRegex.exec(xml)) !== null) {
    const body = pm[1];
    const styleMatch = body.match(/w:pStyle\s+w:val="([^"]+)"/);
    const style = styleMatch?.[1] ?? "";
    let level: 1 | 2 | 3 | null = null;
    if (/Heading1|Title/i.test(style)) level = 1;
    else if (/Heading2|Subtitle/i.test(style)) level = 2;
    else if (/Heading3/i.test(style)) level = 3;
    if (!level) continue;

    const tRegex = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g;
    const runs: string[] = [];
    let tm: RegExpExecArray | null;
    while ((tm = tRegex.exec(body)) !== null) {
      runs.push(decodeXmlEntities(tm[1]));
    }
    const text = runs.join("").trim();
    if (text) headings.push({ level, text });
  }
  return headings;
}

export interface DocxDiffLine {
  kind: "unchanged" | "added" | "removed";
  text: string;
}

export interface DocxDiffResult {
  lines: DocxDiffLine[];
  addedCount: number;
  removedCount: number;
  unchangedCount: number;
}

/**
 * 두 DOCX 버전의 추출 텍스트를 비파괴 줄 단위로 비교한다 (DOCX-250 / CORE-054).
 */
export function diffDocxPlainText(beforeText: string, afterText: string): DocxDiffResult {
  const a = beforeText.split(/\r?\n/).filter((l) => l.trim().length > 0);
  const b = afterText.split(/\r?\n/).filter((l) => l.trim().length > 0);

  // LCS matrix
  const m = a.length;
  const n = b.length;
  const dp: number[][] = Array.from({ length: m + 1 }, () => new Array<number>(n + 1).fill(0));
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }

  const lines: DocxDiffLine[] = [];
  let i = 0;
  let j = 0;
  let addedCount = 0;
  let removedCount = 0;
  let unchangedCount = 0;

  while (i < m && j < n) {
    if (a[i] === b[j]) {
      lines.push({ kind: "unchanged", text: a[i] });
      unchangedCount++;
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      lines.push({ kind: "removed", text: a[i] });
      removedCount++;
      i++;
    } else {
      lines.push({ kind: "added", text: b[j] });
      addedCount++;
      j++;
    }
  }
  while (i < m) {
    lines.push({ kind: "removed", text: a[i++] });
    removedCount++;
  }
  while (j < n) {
    lines.push({ kind: "added", text: b[j++] });
    addedCount++;
  }

  return { lines, addedCount, removedCount, unchangedCount };
}

export interface DocxStructureAudit {
  tableCount: number;
  imageCount: number;
  floatingImageCount: number;
  missingAltTextCount: number;
  hyperlinkCount: number;
  bookmarkCount: number;
  columnCount: number;
  commentCount: number;
  trackedChangeCount: number;
  contentControlCount: number;
  oMathCount: number;
}

/**
 * DOCX 본문의 표·그림(인라인/부동)·하이퍼링크·책갈피·다단·메모·변경추적·콘텐츠 컨트롤·수식(OMML) 수 및 그림 대체 텍스트 누락 여부를 집계한다.
 */
export async function auditDocxStructure(docxBytes: Uint8Array): Promise<DocxStructureAudit> {
  const xml = await readDocumentXmlFromZip(docxBytes);
  if (!xml) {
    return {
      tableCount: 0,
      imageCount: 0,
      floatingImageCount: 0,
      missingAltTextCount: 0,
      hyperlinkCount: 0,
      bookmarkCount: 0,
      columnCount: 1,
      commentCount: 0,
      trackedChangeCount: 0,
      contentControlCount: 0,
      oMathCount: 0,
    };
  }
  const tableCount = (xml.match(/<w:tbl\b/g) ?? []).length;
  const hyperlinkCount = (xml.match(/<w:hyperlink\b/g) ?? []).length;
  const bookmarkCount = (xml.match(/<w:bookmarkStart\b/g) ?? []).length;
  const commentIds = new Set(Array.from(xml.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*?\bw:id=["']([^"']+)["']/g),m=>m[1]));
  const commentCount = commentIds.size;
  const trackedChangeCount = (xml.match(/<w:(?:ins|del)\b/g) ?? []).length;
  const contentControlCount = (xml.match(/<w:sdt\b/g) ?? []).length;
  const oMathCount = (xml.match(/<m:oMath\b/g) ?? []).length;
  const floatingImageCount = (xml.match(/<wp:anchor\b/g) ?? []).length;
  const colsMatch = xml.match(/<w:cols\b[^>]*\bw:num="(\d+)"/);
  const columnCount = colsMatch ? Math.max(1, Number(colsMatch[1])) : 1;

  let imageCount = 0;
  let missingAltTextCount = 0;
  const drawingRegex = /<w:drawing\b[^>]*>([\s\S]*?)<\/w:drawing>/g;
  let m: RegExpExecArray | null;
  while ((m = drawingRegex.exec(xml)) !== null) {
    imageCount++;
    const docPr = m[1].match(/<wp:docPr\b([^>]*?)\/?>/)?.[1] ?? "";
    const descr = docPr.match(/\bdescr="([^"]*)"/)?.[1]?.trim() ?? "";
    if (!descr) missingAltTextCount++;
  }

  return {
    tableCount,
    imageCount,
    floatingImageCount,
    missingAltTextCount,
    hyperlinkCount,
    bookmarkCount,
    columnCount,
    commentCount,
    trackedChangeCount,
    contentControlCount,
    oMathCount,
  };
}
