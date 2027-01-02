import {mapReferences} from "./xlsxSpillReferences.js";
import {arrayMetadata,worksheetOptions} from "./xlsxFormulaOptions.js";
import {strToU8,zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";

// The pinned WASM engine exposes newer error codes such as #CONNECT! as
// text. Only the OOXML error type distinguishes these cells from literal text.
// Repair the boolean cache of direct same-sheet references, never the source.
function restoreErrorTests(xml) {
  if (!/ISERROR\(\$?[A-Z]+\$?\d+\)/i.test(xml)||!xml.includes('t="e"')) return xml;
  const errors=new Set();
  for (const [,attrs] of xml.matchAll(/<c\b([^>]*\st="e"[^>]*)>(?:\s*<f\b[^>]*>[^<]*<\/f>)?\s*<v>#[^<]+<\/v>/g)) {
    const address=/\sr="([A-Z]+\d+)"/.exec(attrs)?.[1];
    if (address) errors.add(address);
  }
  return xml.replace(/<c\b([^>]*)>(\s*<f>ISERROR\((\$?[A-Z]+\$?\d+)\)<\/f>)(?:\s*<v>[^<]*<\/v>)?\s*<\/c>/gi,
    (cell,attrs,formula,ref)=>{
      if (!errors.has(ref.replaceAll("$","").toUpperCase())) return cell;
      return '<c'+attrs.replace(/\st="[^"]*"/,"")+' t="b">'+formula+'<v>1</v></c>';
    });
}

// Load lookup fallbacks into the editor only. The source bytes stay intact.
export function prepareXlsxForEditing(bytes) {
  return mapWorksheets(bytes,true);
}

export function normalizeXlsxFormulaCaches(bytes) {
  return mapWorksheets(bytes,false);
}

function mapWorksheets(bytes,editing) {
  const zip=readZipEntries(bytes);
  const changed=new Map();
  let spill;
  const canSpill=legacy=>(!legacy||zip.entries.has("xl/metadata.xml"))&&(spill??=arrayMetadata(zip,changed));
  const decoder=new TextDecoder("utf-8",{fatal:true,ignoreBOM:true});
  for (const name of zip.entries.keys()) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(name)) continue;
    const data=zip.readEntryBytes(name);
    if (!data || data[0]===0xff || data[0]===0xfe) continue;
    const original=decoder.decode(data);
    const options=worksheetOptions(original,editing,canSpill);
    const xml=mapReferences(editing?options:restoreErrorTests(options),editing);
    if (editing||!/<v>-?(?:0\.)?\d{250}/.test(xml)) {
      if (xml!==original) changed.set(name,strToU8(xml));
      continue;
    }
    // Shorten extremely long numeric caches that Excel cannot parse.
    const fixed=xml.replace(/(<c\b([^>]*)>\s*<f\b[^>]*>[^<]*<\/f>\s*<v>)(-?(?:0\.)?\d{250,})(?=<\/v>)/g,
      (match,prefix,attrs,value)=>{
        const type=/\st\s*=\s*["']([^"']*)["']/.exec(attrs)?.[1];
        const number=Number(value);
        if ((type&&type!=="n")||!Number.isFinite(number)) return match;
        return prefix+number.toExponential();
      });
    if (fixed!==original) changed.set(name,strToU8(fixed));
  }
  if (!changed.size) return bytes;
  const parts=Object.create(null);
  for (const name of zip.entries.keys()) if (!changed.has(name)) parts[name]=zip.readEntryBytes(name);
  for (const [name,bytes] of changed) parts[name]=bytes;
  return zipSync(parts,{level:6});
}
