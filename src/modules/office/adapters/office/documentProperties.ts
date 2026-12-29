import { zipSync } from "fflate";
import { readZipEntries } from "./ooxmlPackage.js";

const cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const dc = "http://purl.org/dc/elements/1.1/";
const terms = "http://purl.org/dc/terms/";
const xsi = "http://www.w3.org/2001/XMLSchema-instance";
const custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const fields = [
  [dc, "dc:title"], [dc, "dc:subject"], [dc, "dc:creator"], [cp, "cp:lastModifiedBy"],
  [terms, "dcterms:created"], [terms, "dcterms:modified"], [dc, "dc:description"], [cp, "cp:keywords"],
];
const corePath = "docProps/core.xml";
const customPath = "docProps/custom.xml";
const encode = (doc: Document) => new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
function parse(xml: string) {
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error("지원하지 않는 속성 XML입니다.");
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  if (doc.querySelector("parsererror")) throw new Error("문서 속성 XML을 읽을 수 없습니다.");
  return doc;
}

export interface Properties {
  coreXml: string;
  customXml: string;
  hasCustomPart: boolean;
  values: string[];
  extras: { name: string; type: string; value: string; pid: string }[];
}

export function readProperties(bytes: Uint8Array): Properties {
  const zip = readZipEntries(bytes);
  const text = (name: string) => new TextDecoder("utf-8", { fatal: true }).decode(zip.readEntryBytes(name) ?? undefined);
  const coreXml = text(corePath) || '<cp:coreProperties xmlns:cp="' + cp + '" xmlns:dc="' + dc +
    '" xmlns:dcterms="' + terms + '" xmlns:xsi="' + xsi + '"/>';
  const customXml = text(customPath) || '<Properties xmlns="' + custom + '" xmlns:vt="' + vt + '"/>';
  const core = parse(coreXml);
  const props = parse(customXml);
  if (core.documentElement.namespaceURI !== cp || props.documentElement.namespaceURI !== custom)
    throw new Error("지원하지 않는 문서 속성 형식입니다.");
  return {
    coreXml, customXml, hasCustomPart: zip.entries.has(customPath),
    values: fields.map(([ns, key]) => core.getElementsByTagNameNS(ns, key.split(":")[1])[0]?.textContent ?? ""),
    extras: Array.from(props.getElementsByTagNameNS(custom, "property"), p => ({
      name: p.getAttribute("name") ?? "", pid: p.getAttribute("pid") ?? "",
      type: p.firstElementChild?.localName ?? "", value: p.firstElementChild?.textContent ?? "",
    })),
  };
}

function ensurePart(types: Document, rels: Document, path: string, isCore: boolean) {
  const kind = isCore ? "core-properties" : "custom-properties";
  const type = isCore ? "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
    : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
  const root = rels.documentElement;
  const link = Array.from(root.children).find(el => el.getAttribute("Type") === type);
  if (link && link.getAttribute("Target")?.replace(/^\//, "") !== path)
    throw new Error("표준 경로 외부의 속성은 변경할 수 없습니다.");
  if (!link) {
    const rel = rels.createElementNS(root.namespaceURI, "Relationship");
    let id = 1;
    while (root.querySelector('[Id="rId' + id + '"]')) id++;
    rel.setAttribute("Id", "rId" + id);
    rel.setAttribute("Type", type);
    rel.setAttribute("Target", path);
    root.append(rel);
  }
  if (!types.querySelector('[PartName="/' + path + '"]')) {
    const el = types.createElementNS(types.documentElement.namespaceURI, "Override");
    el.setAttribute("PartName", "/" + path);
    el.setAttribute("ContentType", "application/vnd.openxmlformats-" +
      (isCore ? "package." : "officedocument.") + kind + "+xml");
    types.documentElement.append(el);
  }
}

export function applyProperties(bytes: Uint8Array, model: Properties) {
  const zip = readZipEntries(bytes);
  const files: Record<string, Uint8Array> = Object.create(null);
  for (const name of zip.entries.keys()) files[name] = zip.readEntryBytes(name)!;
  const types = parse(new TextDecoder().decode(files["[Content_Types].xml"]));
  const rels = parse(new TextDecoder().decode(files["_rels/.rels"]));
  const core = parse(model.coreXml);
  fields.forEach(([ns, key], i) => {
    const value = model.values[i];
    const existing = core.getElementsByTagNameNS(ns, key.split(":")[1])[0];
    if (!value) { existing?.remove(); return; }
    if (existing?.textContent === value) return;
    const node = existing ?? core.createElementNS(ns, key);
    if (ns === terms) {
      core.documentElement.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:dcterms", terms);
      node.setAttributeNS(xsi, "xsi:type", "dcterms:W3CDTF");
    }
    node.textContent = value;
    if (!existing) core.documentElement.append(node);
  });
  files[corePath] = encode(core);
  ensurePart(types, rels, corePath, true);
  const props = parse(model.customXml);
  const old = Array.from(props.getElementsByTagNameNS(custom, "property"));
  let next = old.reduce((max, p) => Math.max(max, Number(p.getAttribute("pid")) || 0), 1);
  for (const el of old) {
    const item = model.extras.find(p => p.pid === el.getAttribute("pid"));
    if (!item) el.remove();
    else if (item.type === "lpwstr" && el.firstElementChild) el.firstElementChild.textContent = item.value;
  }
  for (const item of model.extras.filter(p => !p.pid)) {
    const el = props.createElementNS(custom, "property");
    el.setAttribute("pid", String(++next));
    el.setAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}");
    el.setAttribute("name", item.name);
    const value = props.createElementNS(vt, "vt:lpwstr");
    value.textContent = item.value;
    el.append(value);
    props.documentElement.append(el);
  }
  if (model.hasCustomPart || model.extras.length || files[customPath]) {
    ensurePart(types, rels, customPath, false);
    files[customPath] = encode(props);
  }
  files["_rels/.rels"] = encode(rels);
  files["[Content_Types].xml"] = encode(types);
  return zipSync(files, { level: 6 });
}
