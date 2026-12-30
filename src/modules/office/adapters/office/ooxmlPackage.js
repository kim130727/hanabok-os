import { pairedOriginals, vectorPixels } from "./docxVector.js";
/**
 * OOXML (ECMA-376 Part 2 OPC) package integrity inspector.
 * Verifies:
 *  - ZIP structure, path traversal protection (CORE-067), zip bomb guard (CORE-067)
 *  - Presence of [Content_Types].xml and _rels/.rels (CORE-001)
 *  - Internal relationship target resolution (no dangling parts)
 *  - Macro / OLE detection (CORE-069)
 *  - Format root parts (DOCX / XLSX / PPTX)
 */
import { safeLink, rasterPixels, totalPixels } from "./inputSafety.js";
import { Inflate } from "fflate";
import CRC32 from "crc-32";
import { SaxesParser } from "saxes";

const decoder = new TextDecoder("utf-8", { fatal: true });

// ZIP names use '/' even on Windows. Preserve leading '..' so an escaping
// relationship cannot silently resolve back to a part at the package root.
function normalizePath(path) {
  const parts = [];
  for (const part of path.split("/")) {
    if (!part || part === ".") continue;
    if (part === ".." && parts.length && parts.at(-1) !== "..") parts.pop();
    else parts.push(part);
  }
  return (parts.join("/") || ".") + (path.endsWith("/") ? "/" : "");
}

function inflateBounded(data, size) {
  if (!data.length) throw new Error("INVALID_ZIP: Empty deflate stream");
  const out = new Uint8Array(size);
  let offset = 0;
  const stream = new Inflate(chunk => {
    if (offset + chunk.length > size) throw new Error("ZIP_BOMB_GUARD: Inflated size exceeds declaration");
    out.set(chunk, offset);
    offset += chunk.length;
  });
  // Limit transient output even when a forged directory understates size.
  for (let i = 0; i < data.length; i += 4096) {
    stream.push(data.subarray(i, i + 4096), i + 4096 >= data.length);
  }
  return out.subarray(0, offset);
}

const EOCD_SIG = 0x06054b50;
const CD_SIG = 0x02014b50;
const LFH_SIG = 0x04034b50;

const DEFAULT_LIMITS = {
  maxEntries: 5000,
  maxTotalUncompressedBytes: 100 * 1024 * 1024, // 100 MiB
  maxCompressionRatio: 200,
};

function findEocdOffset(buf, view) {
  const minOffset = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minOffset; i--) {
    if (view.getUint32(i, true) === EOCD_SIG && i + 22 + view.getUint16(i + 20, true) === buf.length) return i;
  }
  return -1;
}

export function readZipEntries(input, overrides = {}) {
  const limits = { ...DEFAULT_LIMITS, ...overrides };
  const buf = input instanceof Uint8Array ? input : new Uint8Array(input);
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const eocdOffset = findEocdOffset(buf, view);
  if (eocdOffset < 0) {
    throw new Error("INVALID_ZIP: End of Central Directory signature not found");
  }

  const totalEntries = view.getUint16(eocdOffset + 10, true);
  const cdSize = view.getUint32(eocdOffset + 12, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);

  if (totalEntries > limits.maxEntries) {
    throw new Error(`ZIP_BOMB_GUARD: Entry count ${totalEntries} exceeds limit ${limits.maxEntries}`);
  }
  if (cdOffset + cdSize > eocdOffset) {
    throw new Error("INVALID_ZIP: Central directory exceeds buffer length");
  }

  const entries = new Map();
  let offset = cdOffset;
  let totalUncompressed = 0;

  for (let i = 0; i < totalEntries; i++) {
    if (offset + 46 > cdOffset + cdSize || view.getUint32(offset, true) !== CD_SIG) {
      throw new Error(`INVALID_ZIP: Corrupt central directory header at index ${i}`);
    }
    if (view.getUint16(offset + 8, true) & 1) throw new Error("ZIP_ENCRYPTED");
    const method = view.getUint16(offset + 10, true);
    const crc = view.getUint32(offset + 16, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const uncompressedSize = view.getUint32(offset + 24, true);
    const nameLen = view.getUint16(offset + 28, true);
    const extraLen = view.getUint16(offset + 30, true);
    const commentLen = view.getUint16(offset + 32, true);
    const localHeaderOffset = view.getUint32(offset + 42, true);

    const rawName = decoder.decode(buf.subarray(offset + 46, offset + 46 + nameLen));
    offset += 46 + nameLen + extraLen + commentLen;
    if (offset > cdOffset + cdSize) throw new Error("INVALID_ZIP: Truncated directory entry");

    // CORE-067: Path traversal check
    if (
      !rawName || rawName.includes("\0") || /^[A-Za-z]:/.test(rawName) ||
      rawName.startsWith("/") ||
      rawName.startsWith("\\") ||
      rawName.includes("\\") ||
      rawName.split("/").includes("..")
    ) {
      throw new Error(`ZIP_PATH_TRAVERSAL: Unsafe entry path "${rawName}"`);
    }

    const name = normalizePath(rawName);
    if (name === "." || name === "./" || /^[A-Za-z]:/.test(name)) throw new Error("ZIP_PATH_TRAVERSAL: Invalid path");
    if (entries.has(name)) throw new Error("ZIP_DUPLICATE: " + name);
    totalUncompressed += uncompressedSize;
    if (totalUncompressed > limits.maxTotalUncompressedBytes) {
      throw new Error(`ZIP_BOMB_GUARD: Total uncompressed bytes ${totalUncompressed} exceeds limit`);
    }
    if (uncompressedSize > compressedSize * limits.maxCompressionRatio) {
      throw new Error(
        `ZIP_BOMB_GUARD: Compression ratio ${(uncompressedSize / compressedSize).toFixed(1)} exceeds limit on "${rawName}"`,
      );
    }

    entries.set(name, {
      name, rawName, crc,
      method,
      compressedSize,
      uncompressedSize,
      localHeaderOffset,
    });
  }

  if (offset !== cdOffset + cdSize) throw new Error("INVALID_ZIP: Directory size mismatch");

  function readEntryBytes(name) {
    const meta = entries.get(name);
    if (!meta) return null;
    const lfh = meta.localHeaderOffset;
    if (lfh + 30 > buf.length || view.getUint32(lfh, true) !== LFH_SIG) {
      throw new Error(`INVALID_ZIP: Corrupt local file header for "${name}"`);
    }
    const nameLen = view.getUint16(lfh + 26, true);
    const extraLen = view.getUint16(lfh + 28, true);
    const dataStart = lfh + 30 + nameLen + extraLen;
    if (dataStart + meta.compressedSize > cdOffset || view.getUint16(lfh + 8, true) !== meta.method ||
        decoder.decode(buf.subarray(lfh + 30, lfh + 30 + nameLen)) !== meta.rawName) {
      throw new Error("INVALID_ZIP: Local header mismatch for " + name);
    }
    const compressed = buf.subarray(dataStart, dataStart + meta.compressedSize);

    if (meta.method !== 0 && meta.method !== 8) throw new Error("UNSUPPORTED_ZIP_METHOD: " + meta.method);
    const bytes = meta.method === 0 ? compressed :
      inflateBounded(compressed, meta.uncompressedSize);
    if (bytes.length !== meta.uncompressedSize) throw new Error("INVALID_ZIP: Size mismatch for " + name);
    if ((CRC32.buf(bytes) >>> 0) !== meta.crc) throw new Error("ZIP_CRC: " + name);
    return bytes;
  }

  return { entries, readEntryBytes };
}

function checkXml(text, name, errors) {
  if (text.includes("\0") || /<!DOCTYPE\b|<!ENTITY\b/i.test(text)) {
    errors.push("XML_SECURITY: Forbidden declaration or encoding in " + name);
    return false;
  }
  let depth = 0;
  const parser = new SaxesParser();
  parser.on("opentag", () => {
    if (++depth > 128) throw new Error("XML_DEPTH");
  });
  parser.on("closetag", () => depth--);
  try {
    parser.write(text).close();
    return true;
  } catch (error) {
    errors.push((error.message === "XML_DEPTH" ? "XML_DEPTH" : "INVALID_XML") + ": " + name);
    return false;
  }
}

function parseMetadata(xml, name, errors) {
  const tags = [];
  const parser = new SaxesParser({ xmlns: true });
  const root = name === "[Content_Types].xml" ? "Types" : "Relationships";
  let depth = 0;
  parser.on("opentag", tag => {
    depth++;
    if (depth === 1 && tag.local !== root) errors.push("OPC_XML: Invalid root in " + name);
    if (depth === 2) {
      const attrs = Object.fromEntries(Object.entries(tag.attributes).map(([k, a]) => [k, a.value]));
      tags.push({ kind: tag.local, attrs });
    }
  });
  parser.on("closetag", () => depth--);
  try {
    parser.write(xml).close();
  } catch {
    errors.push("OPC_XML: Invalid XML in " + name);
  }
  return tags;
}

function checkContentTypes(tags, partNames, errors, types) {
  const defaults = new Map(), overrides = new Map();
  for (const { kind, attrs } of tags) {
    const isDefault = kind === "Default";
    const map = isDefault ? defaults : overrides;
    const key = isDefault ? attrs.Extension?.toLowerCase() : attrs.PartName;
    if (!key || (!isDefault && (kind !== "Override" || !key.startsWith("/"))) ||
        !attrs.ContentType?.trim() || map.has(key)) {
      errors.push("CONTENT_TYPE: Invalid or duplicate declaration " + key);
      continue;
    }
    map.set(key, attrs.ContentType);
  }
  const required = new Map([
    ["word/document.xml", "wordprocessingml.document"],
    ["xl/workbook.xml", "spreadsheetml.sheet"],
    ["ppt/presentation.xml", "presentationml.presentation"],
  ]);
  for (const name of partNames) {
    if (name.endsWith("/") || name === "[Content_Types].xml") continue;
    const ext = name.split("/").at(-1).split(".").pop().toLowerCase();
    const type = overrides.get("/" + name) ?? defaults.get(ext);
    if (type) types.set(name, type.toLowerCase());
    const expected = required.has(name) ? "application/vnd.openxmlformats-officedocument." + required.get(name) + ".main+xml"
      : ext === "rels" ? "application/vnd.openxmlformats-package.relationships+xml" : null;
    if (!type || (expected && type !== expected)) errors.push("CONTENT_TYPE: Missing or invalid type for " + name);
  }
}

export function resolveRelTarget(relsPath, target) {
  if (target.startsWith("/")) return normalizePath(target.slice(1));
  // e.g. "_rels/.rels" -> base ""
  // e.g. "word/_rels/document.xml.rels" -> base "word"
  const ownerDir = relsPath.split("/").slice(0, -2);
  return normalizePath([...ownerDir, target].join("/"));
}

/**
 * Inspects an OOXML buffer (.docx, .xlsx, .pptx) and returns a structured validation report.
 */
export function inspectOoxmlPackage(input, expectedFormat) {
  const errors = [];
  const warnings = [];
  const { entries, readEntryBytes } = readZipEntries(input);
  const partNames = [...entries.keys()];

  const hasContentTypes = entries.has("[Content_Types].xml");
  const hasRootRels = entries.has("_rels/.rels");
  if (!hasContentTypes) errors.push("Missing required OPC part: [Content_Types].xml");
  if (!hasRootRels) errors.push("Missing required OPC part: _rels/.rels");

  // Validate parts before passing them to an editor or an image decoder.
  let pixels = totalPixels;
  const relationParts = new Map();
  const types = new Map();
  const vectors = new Set(), documentImages = new Map();
  const checkedImages = new Set();
  if (hasContentTypes) {
    const name = "[Content_Types].xml";
    const manifest = decoder.decode(readEntryBytes(name));
    if (checkXml(manifest, name, errors)) checkContentTypes(parseMetadata(manifest, name, errors), partNames, errors, types);
  }
  for (const name of partNames) {
    if (name === "[Content_Types].xml") continue;
    const bytes = readEntryBytes(name);
    const type = types.get(name) ?? "";
    if (/\.(xml|rels|vml|svg)$/i.test(name) || /[+/]xml$/.test(type)) {
      const text = decoder.decode(bytes);
      if (!checkXml(text, name, errors)) continue;
      if (/\.rels$/i.test(name)) relationParts.set(name, parseMetadata(text, name, errors));
    }
    if (/\.(png|jpe?g|gif|bmp)$/i.test(name) || type.startsWith("image/")) {
      checkedImages.add(name);
      const ext = name.slice(name.lastIndexOf(".")+1).toLowerCase();
      const vector = name.startsWith("word/media/") && entries.has("word/document.xml") &&
        ((ext === "emf" && type === "image/x-emf") || (ext === "svg" && type === "image/svg+xml"));
      if (vector) vectors.add(name);
      const count = vector ? vectorPixels(bytes, ext) : rasterPixels(bytes, ext);
      if (!count || count > pixels) errors.push("IMAGE_LIMIT: " + name);
      else pixels -= count;
    }
  }

  // CORE-069: Detect macros / OLE objects
  const securityFlags = {
    hasVbaMacros: partNames.some((n) => /vbaProject\.bin$/i.test(n)),
    hasOleObjects: partNames.some((n) => /embeddings\/oleObject/i.test(n)),
    externalRelationships: [],
  };

  // Validate all internal relationships resolve to existing ZIP entries
  const relationships = [];
  const danglingTargets = [];
  let totalRelationships = 0;
  for (const [name, tags] of relationParts) {
    const ids = new Set();
    for (const { kind, attrs } of tags) {
      if (kind !== "Relationship") continue;
      const rel = { id: attrs.Id, target: attrs.Target, targetMode: attrs.TargetMode };
      if (!rel.id?.trim() || ids.has(rel.id)) errors.push("REL_ID: Missing or duplicate ID in " + name);
      ids.add(rel.id);
      totalRelationships++;
      relationships.push({ source: name, type: attrs.Type, mode: rel.targetMode ?? "Internal",
        target: rel.targetMode === "External" || !rel.target || rel.target.startsWith("#")
          ? rel.target : resolveRelTarget(name, rel.target) });
      if (rel.targetMode === "External") {
        securityFlags.externalRelationships.push({ relsPath: name, target: rel.target });
        if (!/^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/hyperlink$/.test(attrs.Type) ||
            !safeLink(rel.target)) errors.push("EXTERNAL_REL: " + name);
        continue;
      }
      if ((rel.targetMode && rel.targetMode !== "Internal") || /^[a-z][a-z0-9+.-]*:|\\/i.test(rel.target))
        errors.push("EXTERNAL_REL: " + name);
      if (rel.target?.startsWith("#")) continue;
      const resolved = resolveRelTarget(name, (rel.target ?? "").split("#")[0]);
      if (name === "word/_rels/document.xml.rels" && attrs.Type?.endsWith("/image"))
        documentImages.set(rel.id, resolved);
      else if (vectors.has(resolved)) errors.push("IMAGE_LIMIT: " + name);
      if (attrs.Type?.endsWith("/image") && !checkedImages.has(resolved)) errors.push("IMAGE_LIMIT: " + name);
      if (!rel.target || rel.target.startsWith("//") || !entries.has(resolved) || resolved.endsWith("/")) {
        danglingTargets.push({ relsPath: name, target: rel.target, resolved });
        errors.push(`DANGLING_REL: "${name}" -> "${rel.target}" (resolved "${resolved}" not found)`);
      }
    }
  }

  if (vectors.size) {
    const paired = pairedOriginals(decoder.decode(readEntryBytes("word/document.xml")), documentImages, types);
    for (const name of vectors) if (!paired.has(name)) errors.push("IMAGE_LIMIT: " + name);
  }

  // Format-specific structural checks
  let detectedFormat = "unknown";
  if (entries.has("word/document.xml")) detectedFormat = "docx";
  else if (entries.has("xl/workbook.xml")) detectedFormat = "xlsx";
  else if (entries.has("ppt/presentation.xml")) detectedFormat = "pptx";

  if (expectedFormat && detectedFormat !== expectedFormat) {
    errors.push(`FORMAT_MISMATCH: expected "${expectedFormat}", detected "${detectedFormat}"`);
  }

  if (detectedFormat === "xlsx") {
    const hasSheet = partNames.some((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n));
    if (!hasSheet) errors.push("XLSX_STRUCTURE: No worksheet part found under xl/worksheets/");
  } else if (detectedFormat === "pptx") {
    const hasSlide = partNames.some((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n));
    if (!hasSlide) errors.push("PPTX_STRUCTURE: No slide part found under ppt/slides/");
  }

  return {
    ok: errors.length === 0,
    detectedFormat,
    partCount: partNames.length,
    totalRelationships,
    relationships,
    danglingTargets,
    securityFlags,
    errors,
    warnings,
    partNames,
    readPartText(partName) {
      const bytes = readEntryBytes(partName);
      return bytes ? decoder.decode(bytes) : null;
    },
  };
}
