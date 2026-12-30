import { SaxesParser } from "saxes";
import { imageBytes } from "./inputSafety.js";

const decoder = new TextDecoder("utf-8", { fatal: true });
const shapes = new Set(["svg", "g", "path", "rect", "circle", "ellipse", "line", "polyline", "polygon", "title", "desc", "text", "tspan"]);

function area(w, h) {
  return w > 0 && h > 0 && w <= 8192 && h <= 8192 && w*h <= 16000000 ? Math.ceil(w)*Math.ceil(h) : 0;
}

function svgPixels(bytes) {
  const xml = decoder.decode(bytes);
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) return 0;
  let depth = 0, count = 0, pixels = 0;
  const parser = new SaxesParser({ xmlns: true });
  const reject = () => { throw Error("Unsupported SVG"); };
  parser.on("processinginstruction", reject);
  parser.on("opentag", tag => {
    if (++depth > 64 || ++count > 10000 || tag.uri !== "http://www.w3.org/2000/svg" || !shapes.has(tag.local)) reject();
    if (depth === 1) {
      if (tag.local !== "svg") reject();
      const length = (attr, fallback) => !attr ? fallback :
        /^(?:\d+\.?\d*|\.\d+)(?:px)?$/.test(attr.value) ? parseFloat(attr.value) : 0;
      pixels = area(length(tag.attributes.width, 300), length(tag.attributes.height, 150));
    } else if (tag.local === "svg") reject();
    for (const attr of Object.values(tag.attributes)) {
      if (/^(on|href$|style$|base$)/i.test(attr.local) || /url\s*\(|\\|\/\*/i.test(attr.value)) reject();
    }
  });
  parser.on("closetag", () => depth--);
  parser.write(xml).close();
  return pixels;
}

// EMF is preserved as opaque original data. Do not pass it to a raster decoder.
function emfPixels(bytes) {
  if (bytes.length < 108) return 0;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const uint = i => view.getUint32(i, true), int = i => view.getInt32(i, true);
  if (uint(0) !== 1 || uint(4) < 88 || uint(40) !== 0x464d4520 || uint(48) !== bytes.length) return 0;
  const pixels = area(int(16)-int(8)+1, int(20)-int(12)+1);
  const records = uint(52);
  if (!pixels || records < 2 || records > 100000) return 0;
  let offset = 0;
  for (let i = 0; i < records; i++) {
    if (offset + 8 > bytes.length) return 0;
    const kind = uint(offset), size = uint(offset+4);
    if (size < 8 || size % 4 || offset + size > bytes.length) return 0;
    if (kind === 14) return i === records-1 && size >= 20 && offset+size === bytes.length ? pixels : 0;
    offset += size;
  }
  return 0;
}

export function vectorPixels(bytes, kind) {
  if (bytes.length > imageBytes) return 0;
  try {
    return kind === "svg" ? svgPixels(bytes) : kind === "emf" ? emfPixels(bytes) : 0;
  } catch { return 0; }
}

// Accept only originals associated with a separate, checked PNG in the main DOCX body.
export function pairedOriginals(xml, targets, types) {
  const originals = new Set(), direct = new Set(), stack = [];
  const parser = new SaxesParser({ xmlns: true });
  parser.on("opentag", tag => {
    const embedded = Object.values(tag.attributes).find(attr => attr.local === "embed" &&
      attr.uri === "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
    const target = targets.get(embedded?.value);
    const blip = tag.uri === "http://schemas.openxmlformats.org/drawingml/2006/main" && tag.local === "blip";
    const display = blip ? target : stack[stack.length-1];
    if (target) {
      const vector = tag.local === "svgBlip" && tag.uri === "http://schemas.microsoft.com/office/drawing/2016/SVG/main" && types.get(target) === "image/svg+xml";
      const emf = tag.local === "imgLayer" && tag.uri === "http://schemas.microsoft.com/office/drawing/2010/main" && types.get(target) === "image/x-emf";
      if ((vector || emf) && types.get(display) === "image/png" && /\.png$/i.test(display)) originals.add(target);
      else direct.add(target);
    }
    stack.push(display);
  });
  parser.on("closetag", () => stack.pop());
  try { parser.write(xml).close(); } catch { return new Set(); }
  for (const target of direct) originals.delete(target);
  return originals;
}
