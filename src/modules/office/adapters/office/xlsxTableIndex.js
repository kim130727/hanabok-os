import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {walk} from "./xlsxRangeParts.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {folded} from "./xlsxTableReferences.js";

export function tableHeaderError(columns,index,input) {
  const name=input.trim();
  if (!name || name.length>255 || /[\x00-\x1f\ufffe\uffff]/.test(input))
    return "열 이름을 1~255자로 입력하세요.";
  if (columns.some((s,i)=>i!==index && folded(s.trim())===folded(name)))
    return "이미 사용 중인 열 이름입니다.";
  return "";
}

function relationTargets(zip,read,links,type) {
  const paths=new Map();
  if (zip.entries.has(links)) walk(read(links),({name,attrs:a})=>{
    if (name==="Relationship" && a.TargetMode!=="External" && a.Type.endsWith("/"+type))
      paths.set(a.Id,resolveRelTarget(links,a.Target));
  });
  return paths;
}

function parseTable(path,xml) {
  const nodes=[],buttons=[],sorts=[];
  let root,group,filter;
  walk(xml,(n,p)=>{
    if (!p && n.name==="table") root=n;
    if (p?.name==="table" && n.name==="tableColumns") group=n;
    if (p?.name==="tableColumns" && n.name==="tableColumn") nodes.push(n);
    if (p?.name==="tableColumn" && n.name==="totalsRowFormula") p.formula=n;
    if (p?.name==="tableColumn" && n.name==="calculatedColumnFormula") p.calculated=true;
    if (p?.name==="table" && n.name==="autoFilter") filter=n;
    if (p?.name==="autoFilter" && n.name==="filterColumn") buttons.push(n);
    if (p?.name==="filterColumn") p.criteria=n;
    if (p?.name==="filters" && n.name==="filter") (p.values??=[]).push(n.attrs.val);
    if (n.name==="sortState") sorts.push(n);
  });
  const name=root?.attrs.displayName,area=rectangle(root?.attrs.ref??"");
  const columns=nodes.map(n=>n.attrs.name),totals=Number(root.attrs.totalsRowCount??0);
  const ids=nodes.map(n=>Number(n.attrs.id));
  if (!name || columns.length!==area.cols || columns.some(s=>!s) ||
      new Set(columns.map(folded)).size!==columns.length || Number(group.attrs.count??nodes.length)!==nodes.length ||
      ids.some(n=>!Number.isInteger(n)||n<1) || new Set(ids).size!==ids.length ||
      Number(root.attrs.headerRowCount??1)!==1 || ![0,1].includes(totals) || area.rows<2+totals)
    throw Error("머리글·열 개수·데이터 행이 정상인 표를 선택하세요.");
  return {path,xml,root,group,nodes,filter,buttons,sorts,name,area,columns,totals};
}

export function sheetTables({zip,read,rels,xml}) {
  const links=relationTargets(zip,read,rels,"table"),tables=[];
  if (!links.size) return tables;
  walk(xml,(n,p)=>{
    if (p?.name!=="tableParts" || n.name!=="tablePart") return;
    const path=links.get(n.attrs.rel);
    if (!path) throw Error("표 연결 정보를 확인하세요.");
    tables.push(parseTable(path,read(path)));
  });
  return tables;
}

// Keep only small selection descriptors in the editor. Unsupported tables must
// not prevent unrelated sheets from opening.
export function tableIndex(bytes) {
  const zip=readZipEntries(bytes),result=[];
  if (![...zip.entries.keys()].some(path=>path.startsWith("xl/tables/"))) return result;
  const read=path=>new TextDecoder().decode(zip.readEntryBytes(path));
  const paths=relationTargets(zip,read,"xl/_rels/workbook.xml.rels","worksheet");
  let index=0;
  walk(read("xl/workbook.xml"),(node,parent)=>{
    if (parent?.name!=="sheets" || node.name!=="sheet") return;
    const path=paths.get(node.attrs.rel),sheetId="sheet:"+index++;
    if (!path) return;
    const rels=path.replace(/([^/]+)$/,"_rels/$1.rels");
    if (!zip.entries.has(rels) || !read(rels).includes("/table")) return;
    try {
      for (const {area,name,columns,totals,filter} of sheetTables({zip,read,rels,xml:read(path)}))
        result.push({sheetId,sheet:node.attrs.name,area,name,columns,totals,filtered:!!filter});
    } catch { /* Do not offer structural edits for unsupported tables. */ }
  });
  return result;
}
