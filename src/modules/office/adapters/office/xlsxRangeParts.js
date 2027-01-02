import {SaxesParser} from "saxes";
import {strToU8,zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {position,rectangle,clearSteps} from "./xlsxRangeEdit.js";

// Collect source offsets instead of serializing a DOM. Only the removed
// elements change, including in drawings that also hold non-note objects.
export function walk(xml,close,extraText) {
  const parser=new SaxesParser({xmlns:true});
  const stack=[];
  parser.on("opentag",tag=>{
    const attrs=Object.create(null);
    for (const a of Object.values(tag.attributes)) {
      if (!a.prefix) attrs[a.local]=a.value;
      if (a.local==="id" && a.uri.endsWith("/relationships")) attrs.rel=a.value;
    }
    stack.push({name:tag.local,uri:tag.uri,attrs,tagEnd:parser.position,prefix:tag.prefix?tag.prefix+":" : "",start:xml.lastIndexOf("<",parser.position-1)});
  });
  parser.on("text",text=>{
    const top=stack.at(-1);
    if (top && (top.name==="Row" || top.name==="Column" || top.name==="f" || extraText?.has(top.name))) top.text=(top.text??"")+text;
  });
  parser.on("closetag",()=>{
    const node=stack.pop();
    node.end=parser.position;
    close(node,stack.at(-1));
  });
  parser.write(xml).close();
}
function without(xml,spans) {
  let offset=0;
  const result=[];
  for(const {start,end} of spans.sort((a,b)=>a.start-b.start)) {
    if (start<offset) throw Error("항목 범위가 겹쳐 변경하지 않았습니다.");
    result.push(xml.slice(offset,start));
    offset=end;
  }
  return result.join("")+xml.slice(offset);
}
export function openSheet(bytes,name) {
  const zip=readZipEntries(bytes);
  const read=path=>{
    if (!zip.entries.has(path)) throw Error("통합 문서의 연결 정보를 찾을 수 없습니다.");
    return new TextDecoder("utf-8",{fatal:true,ignoreBOM:true}).decode(zip.readEntryBytes(path));
  };
  let id,path;
  walk(read("xl/workbook.xml"),(node,parent)=>{
    if (node.name==="sheet" && parent?.name==="sheets" && node.attrs.name===name) id=node.attrs.rel;
  });
  const links="xl/_rels/workbook.xml.rels";
  walk(read(links),({name,attrs})=>{
    if (id && name==="Relationship" && attrs.Id===id && attrs.Type.endsWith("/worksheet") && attrs.TargetMode!=="External")
      path=resolveRelTarget(links,attrs.Target);
  });
  if (!path) throw Error("대상 시트를 찾을 수 없습니다.");
  const rels=path.replace(/([^/]+)$/,"_rels/$1.rels");
  return {path,rels,zip,read,xml:read(path)};
}
export function assertWritable(node,parent) {
  if (node.name==="sheetProtection" && parent?.name==="worksheet")
    throw Error("보호된 시트는 범위 편집을 지원하지 않습니다.");
}

export function lineSteps(bytes,name,sheetId,rect,action) {
  if (!["row","column"].includes(action)) throw Error("행 또는 열을 선택하세요.");
  const {xml}=openSheet(bytes,name);
  const cells=[];
  walk(xml,(node,parent)=>{
    assertWritable(node,parent);
    if (parent?.name==="c" && ["f","v","is"].includes(node.name)) parent.hasValue=true;
    if (node.name!=="c" || parent?.name!=="row" || !node.hasValue) return;
    if (!node.attrs.r) throw Error("주소가 없는 셀이 있어 지울 수 없습니다.");
    const p=position(node.attrs.r);
    if (action==="row" ? p.row>=rect.top && p.row<=rect.bottom : p.col>=rect.left && p.col<=rect.right) {
      if (cells.length>=4096) throw Error("값이 있는 셀이 4,096개를 넘습니다. 변경하지 않았습니다.");
      cells.push(p);
    }
  });
  return clearSteps(sheetId,cells,action);
}

function inside(ref,r) {
  const a=rectangle(ref);
  if (a.left>r.right || a.right<r.left || a.top>r.bottom || a.bottom<r.top) return false;
  if (a.left<r.left || a.right>r.right || a.top<r.top || a.bottom>r.bottom)
    throw Error("여러 셀에 걸친 링크 전체를 선택하세요.");
  return true;
}

function removeNotes(rect,rels,relations,read,put) {
  const part=type=>{
    const matches=relations.filter(n=>n.attrs.Type.endsWith("/"+type) && n.attrs.TargetMode!=="External");
    if (matches.length>1) throw Error("연결된 메모 파일을 구별할 수 없습니다.");
    return matches.length ? resolveRelTarget(rels,matches[0].attrs.Target) : null;
  };
  if (relations.some(n=>/threadedComment/i.test(n.attrs.Type)))
    throw Error("스레드 댓글이 있는 시트에서는 메모를 지우지 않습니다.");
  const path=part("comments");
  if (!path) return 0;
  const xml=read(path),removed=[],keys=new Set();
  walk(xml,(node,parent)=>{
    if (node.name==="comment" && parent?.name==="commentList" && inside(node.attrs.ref,rect)) {
      const {row,col}=position(node.attrs.ref);
      keys.add(row+","+col);
      removed.push(node);
    }
  });
  if (!removed.length) return 0;
  put(path,without(xml,removed));
  const vml=part("vmlDrawing");
  if (vml) {
    const drawing=read(vml),shapes=[];
    walk(drawing,(node,parent)=>{
      if (parent?.name==="ClientData" && ["Row","Column"].includes(node.name)) parent[node.name]=node.text?.trim();
      if (node.name==="ClientData" && parent?.name==="shape" && node.attrs.ObjectType==="Note")
        parent.key=node.Row+","+node.Column;
      if (node.name==="shape" && node.uri==="urn:schemas-microsoft-com:vml" && keys.delete(node.key)) shapes.push(node);
    });
    if (keys.size) throw Error("메모와 도형의 위치가 일치하지 않습니다.");
    put(vml,without(drawing,shapes));
  }
  return removed.length;
}

export function clearAnnotation(bytes,name,rect,action) {
  if (action!=="link" && action!=="note") throw Error("지울 항목을 선택하세요.");
  const {zip,read,path,xml,rels}=openSheet(bytes,name);
  const changes=new Map(),relations=[],removed=[],ids=new Set(),keep=new Set();
  const put=(key,value)=>changes.set(key,strToU8(value));
  const relXml=zip.entries.has(rels)?read(rels):"";
  if (relXml) walk(relXml,(node,parent)=>{
    if (node.name==="Relationship" && parent?.name==="Relationships") relations.push(node);
  });
  walk(xml,(node,parent)=>{
    assertWritable(node,parent);
    if (action!=="link") return;
    const id=node.attrs.rel;
    if (node.name==="hyperlink" && parent?.name==="hyperlinks" && node.uri===parent.uri && inside(node.attrs.ref,rect)) {
      removed.push(node);
      if (id) ids.add(id);
    } else if (id) keep.add(id);
  });
  if (action==="note") {
    if (!removeNotes(rect,rels,relations,read,put)) throw Error("선택한 범위에 메모가 없습니다.");
  } else {
    if (!removed.length) throw Error("선택한 범위에 링크가 없습니다.");
    let result=without(xml,removed);
    const empty=[];
    walk(result,(node,parent)=>{
      if (parent) parent.hasChild=true;
      if (node.name==="hyperlinks" && parent?.name==="worksheet" && !node.hasChild) empty.push(node);
    });
    put(path,without(result,empty));
    const unused=relations.filter(({attrs:a})=>a.Type.endsWith("/hyperlink") && ids.has(a.Id) && !keep.has(a.Id));
    if (unused.length) put(rels,without(relXml,unused));
  }
  const parts=Object.create(null);
  for (const entry of zip.entries.keys()) parts[entry]=changes.get(entry)??zip.readEntryBytes(entry);
  return zipSync(parts,{level:6});
}
