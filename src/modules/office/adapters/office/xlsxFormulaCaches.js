import {strToU8,zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";

// WASM writes very large or tiny results as hundreds of decimal digits. Excel may
// reject the sheet before recalculating it. Only shorten numeric formula caches.
export function normalizeXlsxFormulaCaches(bytes) {
  const zip=readZipEntries(bytes);
  const changed=new Map();
  const decoder=new TextDecoder("utf-8",{fatal:true,ignoreBOM:true});
  for (const name of zip.entries.keys()) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(name)) continue;
    const data=zip.readEntryBytes(name);
    if (!data || data[0]===0xff || data[0]===0xfe) continue;
    const xml=decoder.decode(data);
    if (!/<v>-?(?:0\.)?\d{250}/.test(xml)) continue;
    const fixed=xml.replace(/(<c\b([^>]*)>\s*<f\b[^>]*>[^<]*<\/f>\s*<v>)(-?(?:0\.)?\d{250,})(?=<\/v>)/g,
      (match,prefix,attrs,value)=>{
        const type=/\st\s*=\s*["']([^"']*)["']/.exec(attrs)?.[1];
        const number=Number(value);
        if ((type&&type!=="n")||!Number.isFinite(number)) return match;
        return prefix+number.toExponential();
      });
    if (fixed!==xml) changed.set(name,strToU8(fixed));
  }
  if (!changed.size) return bytes;
  const parts=Object.create(null);
  for (const name of zip.entries.keys()) parts[name]=changed.get(name)??zip.readEntryBytes(name);
  return zipSync(parts,{level:6});
}
