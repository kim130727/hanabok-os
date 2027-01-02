import {walk} from "./xlsxRangeParts.js";
import {resolveRelTarget} from "./ooxmlPackage.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {rectangle} from "./xlsxRangeEdit.js";

export const address=(row,col)=>columnName(col+1)+(row+1);
export const contains=(r,p)=>p.row>=r.top && p.row<=r.bottom && p.col>=r.left && p.col<=r.right;
export const intersects=(a,b)=>a.left<=b.right && a.right>=b.left && a.top<=b.bottom && a.bottom>=b.top;
export const escapeText=s=>s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;");
export const tag=(xml,n)=>xml.slice(n.start,n.tagEnd);
export function replace(xml,edits) {
  const out=[];
  let at=0;
  for (const [start,end,body] of edits.sort(([a],[b])=>a-b)) {
    if (start<at) throw Error("붙여넣을 영역이 겹칩니다.");
    out.push(xml.slice(at,start),body);
    at=end;
  }
  return out.join("")+xml.slice(at);
}

// Split only the affected column runs. Keep hidden, outline and style
// attributes of the destination, including when the source has default width.
export function pasteWidths(xml,{source,target}) {
  let columns,data;
  const runs=[];
  walk(xml,(n,p)=>{
    if (p?.name==="worksheet" && n.name==="cols") columns=n;
    if (p?.name==="worksheet" && n.name==="sheetData") data=n;
    if (p?.name==="cols" && n.name==="col") {
      const a=Number(n.attrs.min)-1,b=Number(n.attrs.max)-1;
      if (!Number.isInteger(a)||!Number.isInteger(b)||a<0||a>b||b>16383||a<=(runs.at(-1)?.b??-1))
        throw Error("열 정의가 겹칩니다.");
      runs.push({a,b,n});
    }
  });
  if (!columns || !data) throw Error("복사할 열 너비 설정이 없습니다.");
  const index=[];
  for (const run of runs) for(let c=run.a;c<=run.b;c++) index[c]=run.n;
  const pieces=[];
  for (let c=0;c<Math.max(index.length,target.right+1);) {
    const dest=index[c],inside=c>=target.left && c<=target.right;
    const src=inside?index[source.left+(c-target.left)%source.cols]:dest;
    let last=c;
    if (!inside && dest) last=Math.min(Number(dest.attrs.max)-1,c<target.left?target.left-1:16383);
    if (dest || src?.attrs.width!==undefined) {
      const open=dest?tag(xml,dest):"<"+columns.prefix+"col/>";
      const width=src?.attrs.width;
      const patch=inside?{width:width??null,customWidth:width===undefined?null:1,bestFit:null}:{};
      pieces.push(attributes(open,{min:c+1,max:last+1,...patch})+(dest?xml.slice(dest.tagEnd,dest.end):""));
    }
    c=last+1;
  }
  return replace(xml,[[columns.tagEnd,xml.lastIndexOf("</",columns.end-1),pieces.join("")]]);
}

function rangesWithout(r,t) {
  if (!intersects(r,t)) return [r];
  const out=[];
  function keep(top,left,bottom,right) {
    if (top<=bottom && left<=right) out.push(rectangle(address(top,left)+":"+address(bottom,right)));
  }
  keep(r.top,r.left,t.top-1,r.right);
  keep(t.bottom+1,r.left,r.bottom,r.right);
  const top=Math.max(t.top,r.top),bottom=Math.min(t.bottom,r.bottom);
  keep(top,r.left,bottom,t.left-1);
  keep(top,t.right+1,bottom,r.right);
  return out;
}
const origin=r=>({row:r.top,col:r.left});

export function pasteValidation(xml,{pairs,target},translate,optional=false) {
  let group;
  const rules=[];
  walk(xml,(n,p)=>{
    if (n.name==="dataValidations") {
      if (p?.name!=="worksheet" || group) throw Error("확장 유효성 검사가 있습니다.");
      group=n;
    }
    if (p?.name==="dataValidation" && ["formula1","formula2"].includes(n.name)) (p.formulas??=[]).push(n);
    if (n.name==="dataValidation" && p?.name==="dataValidations") {
      const areas=n.attrs.sqref.trim().split(/\s+/).map(rectangle);
      rules.push({n,areas,from:origin(areas[0])});
    }
  },new Set(["formula1","formula2"]));
  if (!group && optional) return xml;
  if (!group) throw Error("복사할 유효성 검사가 없습니다.");
  const copies=new Map();
  for (const {from,to} of pairs) {
    const rule=rules.find(r=>r.areas.some(area=>contains(area,from)));
    if (!rule) continue;
    const key=rule.n.start+":"+(to.row-from.row)+":"+(to.col-from.col);
    if (!copies.has(key)) copies.set(key,{rule,refs:[]});
    copies.get(key).refs.push(address(to.row,to.col));
  }
  if (!copies.size && optional) return xml;
  if (!copies.size) throw Error("원본에 유효성 검사가 없습니다.");
  const result=[];
  function append({n,from},refs,copy) {
    if (!refs.length) return;
    const first=origin(rectangle(refs[0])),changes=[];
    const open=attributes(tag(xml,n),{sqref:refs.join(" ")});
    changes.push([0,n.tagEnd-n.start,copy?open.replace(/\s+\w+:uid="[^"]*"/g,""):open]);
    for(const f of n.formulas??[]) {
      if (!f.text || (first.row===from.row && first.col===from.col)) continue;
      const formula=translate(f.text,from,first);
      changes.push([f.tagEnd-n.start,xml.lastIndexOf("</",f.end-1)-n.start,escapeText(formula)]);
    }
    result.push(replace(xml.slice(n.start,n.end),changes));
  }
  for (const rule of rules) {
    const keep=rule.areas.flatMap(a=>rangesWithout(a,target)).map(r=>r.a1);
    append(rule,keep,false);
  }
  for (const {rule,refs} of copies.values()) append(rule,refs,true);
  const body=attributes(tag(xml,group),{count:result.length})+result.join("")+"</"+group.prefix+"dataValidations>";
  return replace(xml,[[group.start,group.end,body]]);
}

export function pasteNotes({zip,read,rels},{pairs},put,optional=false) {
  const parts={};
  if (zip.entries.has(rels)) walk(read(rels),n=>{
    if (n.name!=="Relationship" || n.attrs.TargetMode==="External") return;
    const type=n.attrs.Type.split("/").at(-1);
    if (/threadedComment/i.test(type)) throw Error("스레드 댓글은 복사할 수 없습니다.");
    if (type==="comments" || type==="vmlDrawing") {
      if (parts[type]) throw Error("메모 파일을 구분할 수 없습니다.");
      parts[type]=resolveRelTarget(rels,n.attrs.Target);
    }
  });
  if (optional && !parts.comments) return;
  if (!parts.comments || !parts.vmlDrawing) throw Error("복사할 메모가 없습니다.");
  const xml=read(parts.comments),vml=read(parts.vmlDrawing);
  const notes=new Map(),shapes=new Map();
  let list,drawing,id=1024;
  walk(xml,(n,p)=>{
    if (n.name==="commentList") list=n;
    if (n.name==="comment" && p?.name==="commentList") notes.set(n.attrs.ref,n);
  });
  walk(vml,(n,p)=>{
    if (!p) drawing=n;
    if (p?.name==="ClientData" && ["Anchor","Row","Column"].includes(n.name)) p[n.name]=n;
    if (n.name==="ClientData" && n.attrs.ObjectType==="Note" && p?.name==="shape") p.note=n;
    if (n.name==="shape") {
      id=Math.max(id,Number(n.attrs.id?.match(/_s(\d+)$/)?.[1]??0));
      if (n.note?.Row && n.note.Column)
        shapes.set(address(Number(n.note.Row.text),Number(n.note.Column.text)),n);
    }
  },new Set(["Anchor"]));
  const comments=[],drawings=[];
  function insert(src,root,old,edits,body) {
    const at=old?.start??src.lastIndexOf("</",root.end-1);
    edits.push([at,old?.end??at,body]);
  }
  for (const {from,to} of pairs) {
    const key=address(from.row,from.col),ref=address(to.row,to.col);
    const note=notes.get(key),shape=shapes.get(key);
    if (!note) continue;
    if (!shape || notes.has(ref)!==shapes.has(ref)) throw Error("메모와 도형의 위치가 다릅니다.");
    const open=attributes(tag(xml,note),{ref}).replace(/\s+\w+:uid="[^"]*"/g,"");
    insert(xml,list,notes.get(ref),comments,open+xml.slice(note.tagEnd,note.end));
    const {Row,Column,Anchor}=shape.note;
    const changes=[[0,shape.tagEnd-shape.start,attributes(tag(vml,shape),{id:"_x0000_s"+(++id)})]];
    function value(n,v) {changes.push([n.tagEnd-shape.start,vml.lastIndexOf("</",n.end-1)-shape.start,String(v)]);}
    value(Row,to.row);
    value(Column,to.col);
    if (Anchor) {
      const a=Anchor.text.split(",").map(Number);
      if (a.length!==8 || !a.every(Number.isFinite)) throw Error("메모 위치를 확인하세요.");
      for (const i of [0,4]) a[i]=Math.max(0,Math.min(16383,a[i]+to.col-from.col));
      for (const i of [2,6]) a[i]=Math.max(0,Math.min(1048575,a[i]+to.row-from.row));
      value(Anchor,a.join(", "));
    }
    insert(vml,drawing,shapes.get(ref),drawings,replace(vml.slice(shape.start,shape.end),changes));
  }
  if (!comments.length && optional) return;
  if (!comments.length) throw Error("원본에 메모가 없습니다.");
  put(parts.comments,replace(xml,comments));
  put(parts.vmlDrawing,replace(vml,drawings));
}
