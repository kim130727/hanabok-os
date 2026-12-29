import { SaxesParser } from "saxes";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const strict = /^http:\/\/purl\.oclc\.org\/ooxml\/(wordprocessingml|spreadsheetml|presentationml|drawingml)\/main$/;
const transitional = /^http:\/\/schemas\.openxmlformats\.org\/(wordprocessingml|spreadsheetml|presentationml|drawingml)\/2006\/main$/;

// Inspect original markup without rewriting namespaces or discarding unselected branches.
export function inspectMarkup(xml, supported = new Set()) {
  const parser = new SaxesParser({ xmlns: true });
  const stack = [];
  const families = new Set();
  const extensions = [], ignorable = [], attributes = [], selections = [], errors = [];
  const tokens = value => value?.trim().split(/\s+/).filter(Boolean) ?? [];
  parser.on("doctype", () => { throw new Error("XML_SECURITY"); });
  parser.on("opentag", tag => {
    const parent = stack.at(-1);
    const frame = {
      active: parent?.active ?? true,
      ignored: parent?.ignored ?? new Set(),
      selection: parent?.selection,
    };
    stack.push(frame);
    if (strict.test(tag.uri)) families.add("Strict");
    if (transitional.test(tag.uri)) families.add("Transitional");
    const attrs = Object.values(tag.attributes);
    const declaration = attrs.find(a => a.uri === MC && a.local === "Ignorable");
    if (declaration) {
      frame.ignored = new Set(frame.ignored);
      for (const prefix of tokens(declaration.value)) {
        const uri = parser.resolve(prefix);
        if (!uri) errors.push("MC_UNBOUND_PREFIX");
        else {
          frame.ignored.add(uri);
          ignorable.push(uri);
        }
      }
    }
    for (const a of attrs) {
      if (frame.ignored.has(a.uri)) attributes.push([tag.uri, tag.local, a.uri, a.local, a.value]);
    }
    if (tag.local === "extLst") frame.extensions = new Set();
    if (tag.local === "ext" && parent?.extensions) {
      const uri = tag.attributes.uri?.value;
      if (uri && parent.extensions.has(uri)) errors.push("EXT_URI_COLLISION");
      if (uri) {
        parent.extensions.add(uri);
        extensions.push([tag.uri, uri]);
      }
    }
    if (tag.uri === MC && tag.local === "AlternateContent") {
      frame.alternate = true;
    } else if (parent?.alternate) {
      frame.active = false;
      if (!parent.active || parent.chosen || tag.uri !== MC) return;
      if (tag.local === "Choice") {
        const required = tokens(tag.attributes.Requires?.value).map(p => parser.resolve(p));
        if (!required.length || required.includes(undefined)) {
          errors.push("MC_REQUIRES");
          return;
        }
        if (!required.every(uri => supported.has(uri))) return;
      } else if (tag.local !== "Fallback") return;
      parent.chosen = true;
      frame.active = true;
      frame.selection = { branch: tag.local, text: "" };
      selections.push(frame.selection);
    }
  });
  function append(text) {
    const frame = stack.at(-1);
    if (frame?.active && frame.selection) frame.selection.text += text;
  }
  parser.on("text", append);
  parser.on("cdata", append);
  parser.on("closetag", () => {
    const frame = stack.pop();
    if (frame.alternate && frame.active && !frame.chosen) errors.push("MC_NO_BRANCH");
    if (frame.active && frame.selection && stack.at(-1)?.selection &&
        frame.selection !== stack.at(-1).selection) stack.at(-1).selection.text += frame.selection.text;
  });
  try {
    parser.write(xml).close();
  } catch (error) {
    errors.push(error.message === "XML_SECURITY" ? "XML_SECURITY" : "INVALID_XML");
  }
  return { families: [...families], ignorable, attributes, extensions, selections, errors };
}

// Match by expanded names and multiplicity, independently of prefix and relationship ID.
function hasLoss(before, after) {
  const counts = new Map();
  for (const item of after) {
    const key = JSON.stringify(item);
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  for (const item of before) {
    const key = JSON.stringify(item);
    if (!counts.get(key)) return true;
    counts.set(key, counts.get(key) - 1);
  }
  return false;
}

export function compareMarkup(before, after, allowedRemoved, supported) {
  const errors = [], warnings = [], selections = [];
  const families = new Set();
  const remaining = new Set(after.partNames);
  const removedByPolicy = part => allowedRemoved.has(part) && !remaining.has(part);
  const retained = before.relationships.filter(r =>
    !removedByPolicy(r.source) && !(r.mode === "Internal" && removedByPolicy(r.target)));
  if (hasLoss(retained, after.relationships)) errors.push("RELATIONSHIP_LOSS");
  const original = new Set(before.partNames);
  for (const part of after.partNames) {
    if (!part.endsWith(".xml") || part === "[Content_Types].xml") continue;
    const current = inspectMarkup(after.readPartText(part), supported);
    current.families.forEach(family => families.add(family));
    for (const selection of current.selections) selections.push({ part, ...selection });
    for (const code of current.errors) {
      (code === "MC_NO_BRANCH" ? warnings : errors).push(code + ": " + part);
    }
    if (!original.has(part)) continue;
    const previous = inspectMarkup(before.readPartText(part), supported);
    if (previous.errors.includes("INVALID_XML")) errors.push("BEFORE_INVALID_XML: " + part);
    if (hasLoss(previous.ignorable, current.ignorable)) errors.push("MC_IGNORABLE_LOSS: " + part);
    if (hasLoss(previous.extensions, current.extensions)) errors.push("EXT_URI_LOSS: " + part);
    if (hasLoss(previous.attributes, current.attributes)) errors.push("MC_ATTRIBUTE_LOSS: " + part);
  }
  if (families.size > 1) warnings.push("MIXED_CONFORMANCE");
  return { errors, warnings, families: [...families], selections };
}
