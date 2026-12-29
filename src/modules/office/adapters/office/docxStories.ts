import { zipSync } from "fflate";
import { readZipEntries } from "./ooxmlPackage.js";
import { locate, patchStoryXml, type DocxStoryField } from "./docxIme";

const decoder = new TextDecoder('utf-8',{fatal:true});

export function readStoryFields(bytes: Uint8Array): DocxStoryField[] {
  try {
    return collectStoryFields(bytes);
  } catch {
    // Optional fields must not prevent the SDK from opening other encodings.
    return [];
  }
}

function collectStoryFields(bytes: Uint8Array): DocxStoryField[] {
  const zip = readZipEntries(bytes);
  const fields: DocxStoryField[] = [];
  if (zip.entries.has('word/settings.xml') && decoder.decode(zip.readEntryBytes('word/settings.xml')!).includes('<w:documentProtection')) return [];
  for (const part of zip.entries.keys()) {
    if (!/^word\/(?:document|header\d+)\.xml$/.test(part)) continue;
    const xml = decoder.decode(zip.readEntryBytes(part)!);
    fields.push(...locate(part,xml));
    if (fields.length > 200) return [];
  }
  return fields;
}

export function applyStoryFields(bytes: Uint8Array, changes: ReadonlyMap<DocxStoryField,string>) {
  if (!changes.size) return bytes;
  const zip = readZipEntries(bytes);
  const files: Record<string,Uint8Array> = Object.create(null);
  for (const name of zip.entries.keys()) files[name] = zip.readEntryBytes(name)!;
  for (const part of new Set([...changes.keys()].map(field=>field.part))) {
    if (!files[part]) throw new Error("편집 중인 문서 영역이 사라졌습니다.");
    const xml = decoder.decode(files[part]);
    files[part] = new TextEncoder().encode(patchStoryXml(part,xml,changes));
  }
  return zipSync(files,{level:6});
}
