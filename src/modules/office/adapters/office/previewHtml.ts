import DOMPurify from "dompurify";
import { imageBytes, inlineImagePixels, safeLink, totalPixels } from "./inputSafety.js";

const tags = ("div section article header footer main aside h1 h2 h3 h4 h5 h6 p span br hr strong b i em u s del ins " +
  "small sub sup mark blockquote pre code kbd ol ul li dl dt dd table caption colgroup col thead tbody tfoot tr th td " +
  "figure figcaption time ruby rt rp a img").split(" ");

function presentation(style: string) {
  // Preserve simple typography without accepting resource URLs, CSS variables or positioning.
  return style.split(";").filter(rule =>
    /^\s*(?:color|background-color|background|font-weight|font-size|font-style|text-align|text-decoration|line-height|padding|margin|border-radius)\s*:\s*[-#\w.% ]{1,64}$/i.test(rule)
  ).join(";");
}

export function previewHtml(source: string, markdown = false) {
  // Parse in an inert template document so no resources load before filtering.
  const template = document.createElement("template");
  template.innerHTML = source;
  const root = template.content.ownerDocument.createElement("div");
  root.append(template.content);
  DOMPurify.sanitize(root, {
    IN_PLACE: true,
    ALLOWED_TAGS: tags,
    ALLOWED_ATTR: ["alt","title","href","src","rowspan","colspan","scope","lang","dir","style", ...(markdown ? ["class"] : [])],
    ALLOW_DATA_ATTR: false,
    ALLOW_ARIA_ATTR: false,
  });
  let pixels = totalPixels;
  let encoded = Math.ceil(imageBytes / 3) * 4 + 32;
  for (const el of root.querySelectorAll("[href],[src],[style],img")) {
    const style = presentation(el.getAttribute("style") ?? "");
    if (style) el.setAttribute("style", style);
    else el.removeAttribute("style");
    if (el.localName === "a" && safeLink(el.getAttribute("href"))) {
      el.setAttribute("rel", "noopener noreferrer");
      el.setAttribute("target", "_blank");
    } else el.removeAttribute("href");
    if (el.localName !== "img") {
      el.removeAttribute("src");
      continue;
    }
    const src = el.getAttribute("src") ?? "";
    const count = src.length <= encoded ? inlineImagePixels(src) : 0;
    if (!count || count > pixels) {
      el.replaceWith(root.ownerDocument.createTextNode(el.getAttribute("alt") || "[그림 차단]"));
      continue;
    }
    pixels -= count;
    encoded -= src.length;
  }
  return root.innerHTML;
}
