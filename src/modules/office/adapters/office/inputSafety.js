// Shared by the browser preview, package inspector worker and Node verification.
export function safeLink(value) {
  if (!value || /[\u0000-\u0020\u007f\\]/.test(value)) return false;
  if (/^#[\w.-]+$/.test(value)) return true;
  if (!/^(https?:\/\/|mailto:)/i.test(value)) return false;
  try {
    const url = new URL(value);
    return !url.username && !url.password && (url.protocol === "mailto:" ? !!url.pathname : !!url.hostname);
  } catch {
    return false;
  }
}

export function downloadName(title, extension) {
  const ext = /^(docx|xlsx|pptx|hwp|hwpx|csv|pdf|md|txt)$/i.test(extension) ? extension.toLowerCase() : "bin";
  let stem = title.normalize("NFC").replace(/[\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069<>:"/\\|?*]/g, "_")
    .replace(/^[.\s]+|[.\s]+$/g, "");
  if (stem.toLowerCase().endsWith("." + ext)) stem = stem.slice(0, -ext.length - 1);
  stem = Array.from(stem).slice(0, 80).join("").replace(/[.\s]+$/g, "");
  if (/^(con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³]) *(?:\.|$)/i.test(stem)) stem = "_" + stem;
  return (stem || "document") + "." + ext;
}

export const imageBytes = 8 * 1024 * 1024;
export const totalPixels = 64 * 1024 * 1024;

function dimensions(w, h) {
  return w > 0 && h > 0 && w <= 8192 && h <= 8192 && w * h <= 16 * 1024 * 1024 ? w * h : 0;
}

// Read dimensions without invoking the browser's image decoder.
export function rasterPixels(bytes, format) {
  if (bytes.length < 10 || bytes.length > imageBytes) return 0;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  switch (format) {
    case "png":
      if (bytes.length < 33 || view.getUint32(0) !== 0x89504e47 || view.getUint32(4) !== 0x0d0a1a0a ||
          view.getUint32(8) !== 13 || view.getUint32(12) !== 0x49484452) return 0;
      return dimensions(view.getUint32(16), view.getUint32(20));
    case "gif":
      if (view.getUint32(0) !== 0x47494638 || ![0x3761,0x3961].includes(view.getUint16(4))) return 0;
      return dimensions(view.getUint16(6,true), view.getUint16(8,true));
    case "bmp":
      if (bytes.length < 54 || view.getUint16(0) !== 0x424d || view.getUint32(14,true) < 40) return 0;
      return dimensions(view.getInt32(18,true), Math.abs(view.getInt32(22,true)));
    case "jpg":
    case "jpeg": {
      if (view.getUint16(0) !== 0xffd8) return 0;
      let i = 2;
      while (i + 4 <= bytes.length && bytes[i++] === 0xff) {
        while (bytes[i] === 0xff) i++;
        if (i + 3 > bytes.length) return 0;
        const marker = bytes[i++];
        const size = view.getUint16(i);
        if (size < 2 || i + size > bytes.length || marker === 0xda || marker === 0xd9) return 0;
        if ([0xc0,0xc1,0xc2].includes(marker) && size >= 8)
          return dimensions(view.getUint16(i+5), view.getUint16(i+3));
        i += size;
      }
    }
  }
  return 0;
}

export function inlineImagePixels(src) {
  if (!src || src.length > Math.ceil(imageBytes / 3) * 4 + 32) return 0;
  const match = /^data:image\/(png|jpeg);base64,([a-z0-9+/]+={0,2})$/i.exec(src);
  if (!match) return 0;
  try {
    const data = atob(match[2]);
    const bytes = new Uint8Array(data.length);
    for (let i=0; i<data.length; i++) bytes[i] = data.charCodeAt(i);
    return rasterPixels(bytes, match[1].toLowerCase());
  } catch {
    return 0;
  }
}
