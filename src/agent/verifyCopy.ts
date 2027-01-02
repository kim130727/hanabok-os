import { SaxesParser } from "saxes";
import { inspectOoxmlPackage } from "../modules/office/adapters/office/ooxmlPackage.js";
import type { prepareTemplateBindings } from "../modules/office/adapters/office/templateBinder";

type Report = ReturnType<typeof prepareTemplateBindings>["report"];
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
function requirePart(ok: unknown): asserts ok {
  if (!ok) throw new Error("DOCX 무결성 검사 실패");
}

// Only accept the structure emitted by the approved synthetic DOCX generator.
export function verifyCopy(bytes: Uint8Array, title: string, expected: Report) {
  const doc = inspectOoxmlPackage(bytes, "docx");
  requirePart(
    doc.ok &&
      !doc.securityFlags.hasVbaMacros &&
      !doc.securityFlags.hasOleObjects,
  );
  const xml = doc.readPartText("word/document.xml");
  const rels = doc.readPartText("_rels/.rels");
  requirePart(xml && rels && doc.readPartText("word/_rels/document.xml.rels"));
  let main = 0;
  const root = new SaxesParser({ xmlns: true });
  root.on("opentag", (tag) => {
    if (
      tag.uri === REL &&
      tag.local === "Relationship" &&
      tag.attributes.Type?.value === MAIN
    ) {
      requirePart(
        tag.attributes.Target?.value.replace(/^\//, "") === "word/document.xml",
      );
      main++;
    }
  });
  root.write(rels).close();
  requirePart(main === 1);
  const values = new Map<string, string>();
  let control = false,
    content = false,
    reading = false,
    key = "",
    value = "",
    paragraph = "",
    matchedTitle = false;
  const stack: string[] = [],
    rows: string[][] = [];
  let cells: string[] = [];
  const parser = new SaxesParser({ xmlns: true });
  parser.on("opentag", (tag) => {
    const name = tag.uri === W ? tag.local : "";
    const parent = stack.at(-1);
    stack.push(name);
    if (stack.length === 1) requirePart(name === "document");
    switch (name) {
      case "tr":
        cells = [];
        break;
      case "p":
        paragraph = "";
        break;
      case "sdt":
        requirePart(!control && parent === "p");
        control = true;
        key = "";
        value = "";
        break;
      case "tag":
        if (control) {
          requirePart(!key && parent === "sdtPr");
          key =
            Object.values(tag.attributes).find(
              (a) => a.uri === W && a.local === "val",
            )?.value ?? "";
          requirePart(key && !values.has(key));
        }
        break;
      case "sdtContent":
        requirePart(control && key && parent === "sdt" && !content);
        content = true;
        break;
      case "br":
        if (content) value += "\n";
        break;
      case "t":
        reading = true;
        break;
      case "showingPlcHdr":
      case "instrText":
      case "fldSimple":
        requirePart(false);
    }
  });
  parser.on("text", (s) => {
    if (reading) {
      paragraph += s;
      if (content) value += s;
    }
  });
  parser.on("closetag", () => {
    switch (stack.pop()) {
      case "tc":
        cells.push(paragraph);
        break;
      case "tr":
        rows.push(cells);
        break;
      case "p":
        if (paragraph === "문서 제목: " + title) matchedTitle = true;
        break;
      case "t":
        reading = false;
        break;
      case "sdtContent":
        content = false;
        values.set(key, value);
        break;
      case "sdt":
        requirePart(values.has(key));
        control = false;
        break;
    }
  });
  parser.write(xml).close();
  requirePart(
    rows.length === expected.length + 1 &&
      expected.every(
        (r, i) => rows[i + 1][0] === r.label && rows[i + 1][1] === r.target,
      ),
  );
  requirePart(
    matchedTitle &&
      values.size === expected.length &&
      new Set(expected.map((x) => x.target)).size === expected.length,
  );
  for (const row of expected)
    requirePart(
      values.get(row.target) === row.formattedValue.replace(/\r\n/g, "\n"),
    );
  return values;
}
