import {walk} from "./xlsxRangeParts.js";
import {rectangle,position} from "./xlsxRangeEdit.js";
import {columnName} from "./xlsxDimensions.js";

// Excel serializes # and @ as ANCHORARRAY and SINGLE. Keep only simple,
// same-sheet forms in a reversible numeric branch while editing with WASM.
export function referenceInput(input) {
  const sum=/^=SUM\(([A-Z]{1,3}\d+)#\)$/i.exec(input);
  const single=/^=@([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)$/i.exec(input);
  if (sum) return "SUM(_xlfn.ANCHORARRAY("+sum[1].toUpperCase()+"))";
  if (single) return "_xlfn.SINGLE("+single[1].toUpperCase()+")";
}

function lower(formula,address,anchors) {
  const single=/^_xlfn\.SINGLE\(([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)\)$/i.exec(formula);
  const sum=/^SUM\(_xlfn\.ANCHORARRAY\(([A-Z]{1,3}\d+)\)\)$/i.exec(formula);
  if (!single && !sum) return formula;
  const ref=(single??sum)[1].toUpperCase();
  let result;
  if (single) {
    const r=rectangle(ref),p=position(address);
    if (r.count===1) result=ref.split(":")[0];
    else if (r.cols===1 && p.row>=r.top && p.row<=r.bottom) result=columnName(r.left+1)+(p.row+1);
    else if (r.rows===1 && p.col>=r.left && p.col<=r.right) result=columnName(p.col+1)+(r.top+1);
    else result="#VALUE!";
  } else {
    const range=anchors.get(ref);
    result=range?"SUM("+range+")":"#REF!";
  }
  return 'IF(N("hanabok.xlsx.spill:'+formula+'"),0,'+result+')';
}

export function spillReference(input,address,arrays) {
  const formula=referenceInput(input);
  if (!formula) return;
  const anchors=new Map(arrays.filter(a=>a.dynamic).map(a=>[a.address,a.a1]));
  return "="+lower(formula,address,anchors);
}

export function originalSpill(formula) {
  return /^IF\(N\("hanabok\.xlsx\.spill:([^"]+)"\),0,/.exec(formula)?.[1];
}

export function mapReferences(xml,editing,previous) {
  if (!/(?:_xlfn\.(?:SINGLE|ANCHORARRAY)\(|hanabok\.xlsx\.spill:)/i.test(xml)) return xml;
  const anchors=new Map(),refs=[];
  walk(xml,(f,c)=>{
    if (f.name!=="f" || c?.name!=="c" || !c.attrs.r) return;
    if (f.attrs.t==="array" && c.attrs.cm==="1" && f.attrs.ref)
      anchors.set(c.attrs.r,rectangle(f.attrs.ref).a1);
    else if (!f.attrs.t && f.text) refs.push([f,c.attrs.r]);
  });
  const parts=[];
  let at=0;
  for (const [f,address] of refs) {
    const source=originalSpill(f.text)??f.text;
    const compiled=lower(source,address,anchors);
    if (compiled===source || (source!==f.text && (previous?lower(source,address,previous):compiled)!==f.text)) continue;
    const replacement=editing?compiled:source;
    if (replacement===f.text) continue;
    parts.push(xml.slice(at,f.tagEnd),replacement.replaceAll('"',"&quot;"));
    at=f.end-("</"+f.prefix+"f>").length;
  }
  return parts.join("")+xml.slice(at);
}
