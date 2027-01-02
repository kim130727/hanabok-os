import {externalIndex,externalChanged} from "./xlsxExternalFunctions.js";
import { inspectOoxmlPackage } from "./ooxmlPackage.js";
import { compareMarkup } from "./markupCompatibility.js";

// These objects can disappear through normal editor commands. Vendor-specific
// relationships are still protected even if they point at an editable part.
const editableRelation = /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/(?:image|hyperlink|slide|notesSlide|worksheet|chart|drawing|comments|calcChain|sharedStrings|table|vmlDrawing)$/;
const editablePart = /^(?:(?:ppt|xl|word)\/media\/[^/]+|(?:ppt|xl|word)\/(?:charts|drawings|slides|notesSlides|worksheets|tables)\/(?:_rels\/)?(?:chart|drawing|slide|notesSlide|sheet|table)\d+\.xml(?:\.rels)?|xl\/(?:calcChain|sharedStrings|comments\d+)\.xml|word\/comments\.xml)$/;

export function checkOfficeSave(original, candidate, format) {
  const after = inspectOoxmlPackage(candidate, format);
  if (!after.ok) return after.errors[0];
  const before = original.byteLength
    ? inspectOoxmlPackage(original, format)
    : { ok: true, partNames: [], relationships: [] };
  if (!before.ok) return "INVALID_ORIGINAL";
  if (format==="xlsx"&&externalChanged(externalIndex(before),externalIndex(after))) return "EXTERNAL_FORMULA_LOSS";
  const remaining = new Set(after.partNames);
  for (const part of before.partNames) {
    if (part.endsWith("/") || remaining.has(part)) continue;
    if (!editablePart.test(part)) return "SILENT_PART_LOSS";
  }
  const protectedRelations = before.relationships.filter(r => !editableRelation.test(r.type));
  const result = compareMarkup({ ...before, relationships: protectedRelations }, after, new Set(), new Set());
  return result.errors[0] ?? null;
}
