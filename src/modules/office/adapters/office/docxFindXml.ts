import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {W,attr,child,children,on,val} from "./docxTableXml";
import {fieldDocument,scan} from "./docxFieldXml";
import {parse} from "./docxSettingsXml";
import {search,changes,type Piece,type Query,type Range,type Row} from "./docxFind";
import type {Properties} from "./documentProperties";

type Selection={paraId:string|null;paragraphText:string;selectedText:string;before:string};
const rels="word/_rels/document.xml.rels";
const relNS="http://schemas.openxmlformats.org/package/2006/relationships";
const w14="http://schemas.microsoft.com/office/word/2010/wordml";

function inspect(p:Element,area:Row["area"],label:string) {
  let value="";
  const pieces:(Piece&{node:Element})[]=[];
  if (p.getElementsByTagNameNS(W,"rPrChange").length) return;
  for (const r of Array.from(p.children)) {
    if (r.namespaceURI!==W) return;
    if (["pPr","proofErr","bookmarkStart","bookmarkEnd","commentRangeStart","commentRangeEnd"].includes(r.localName)) continue;
    if (r.localName!=="r") return;
    const pr=child(r,"rPr");
    if (on(child(pr,"vanish"))||on(child(pr,"webHidden"))) return;
    const b=on(child(pr,"b")),i=on(child(pr,"i")),u=on(child(pr,"u"))&&val(pr,"u")!=="none";
    for (const node of Array.from(r.children)) {
      if (node.namespaceURI!==W) return;
      if (node.localName==="rPr"||area==="note"&&node.localName==="footnoteRef") continue;
      if (node.localName!=="t"&&node.localName!=="tab") return;
      const start=value.length;
      value+=node.localName==="tab"?"\t":node.textContent??"";
      if (value.length>start) pieces.push({node,start,end:value.length,b,i,u});
    }
  }
  return {area,label,value,pieces};
}

// Assign the replacement to the first run and preserve all unaffected text and run properties.
function patch(p:Element,hits:Range[],replacement:string) {
  const row=inspect(p,"body","");
  if (!row) throw Error("바꿀 문단을 다시 확인하세요.");
  let first=0;
  for (const {start,end,node} of row.pieces) {
    while (first<hits.length&&hits[first].end<=start) first++;
    if (!hits[first]||hits[first].start>=end) continue;
    let value="",offset=start;
    for (let j=first;j<hits.length&&hits[j].start<end;j++) {
      const hit=hits[j];
      if (hit.start>=start) value+=row.value.slice(offset,hit.start)+replacement;
      offset=Math.min(end,hit.end);
    }
    value+=row.value.slice(offset,end);
    if (!value) {node.remove();continue;}
    const t=node.localName==="tab"?node.ownerDocument.createElementNS(W,"w:t"):node;
    t.textContent=value;
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
    if (t!==node) node.replaceWith(t);
  }
}

export function findSource(bytes:Uint8Array,model:Properties,selection:Selection|null,preview?:Uint8Array) {
  const {body,paras,blocked,copy,zip}=fieldDocument(bytes,model,()=>undefined);
  const rows:Row[]=[],indices:number[]=[];
  paras.forEach((p,index)=>{
    const row=!blocked.has(index)&&inspect(p,"body",(index+1)+"문단");
    if (row) {rows.push(row);indices.push(index);}
  });
  const count=rows.length;
  let range:Range|undefined;
  if (selection?.selectedText&&selection.paragraphText.startsWith(selection.before+selection.selectedText)) {
    const candidates=indices.flatMap((p,at)=>rows[at].value===selection.paragraphText&&
      (!selection.paraId||!paras[p].hasAttributeNS(w14,"paraId")||paras[p].getAttributeNS(w14,"paraId")===selection.paraId)?[at]:[]);
    if (candidates.length===1) range={at:candidates[0],start:selection.before.length,end:selection.before.length+selection.selectedText.length};
  }
  const stories=preview?readZipEntries(preview):zip;
  const links=stories.readEntryBytes(rels),seen=new Set<string>();
  const ids=new Set(Array.from(body.getElementsByTagNameNS(W,"headerReference"),ref=>
    ref.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id")));
  let headers=0;
  function add(root:Element,area:Row["area"],label:string) {
    const ps=children(root,"p"),skip=scan(ps,()=>undefined).blocked;
    ps.forEach((p,i)=>{
      const row=!skip.has(i)&&inspect(p,area,label+" · "+(i+1)+"문단");
      if (row) rows.push(row);
    });
  }
  if (links) for (const link of Array.from(parse(links,"Relationships",relNS).documentElement.children)) {
    const type=link.getAttribute("Type")?.split("/").pop();
    if (link.getAttribute("TargetMode")==="External"||
        !(type==="footnotes"||type==="header"&&ids.has(link.getAttribute("Id")))) continue;
    const path=resolveRelTarget(rels,link.getAttribute("Target")??"");
    if (seen.has(path)) continue;
    seen.add(path);
    const raw=stories.readEntryBytes(path);
    if (!raw) throw Error("머리글과 각주 연결을 확인하세요.");
    if (type==="header") add(parse(raw,"hdr").documentElement,"header","머리글 "+(++headers));
    else for (const note of children(parse(raw,"footnotes").documentElement,"footnote")) {
      if (["","normal"].includes(attr(note,"type"))) add(note,"note","각주 "+attr(note,"id"));
    }
  }
  function replace(q:Query,replacement:string,only?:number) {
    const hits=search(rows,q);
    const selected=only===undefined?hits:hits.slice(only,only+1);
    const edits=changes(rows,selected,replacement);
    if (!edits.length) throw Error("바꿀 본문이 없습니다.");
    const groups=new Map<number,Range[]>();
    for (const hit of edits) {
      const p=indices[hit.at];
      if (!groups.has(p)) groups.set(p,[]);
      groups.get(p)!.push(hit);
    }
    return copy(target=>{
      const ps=children(target,"p");
      for (const [index,list] of groups) patch(ps[index],list,replacement);
    });
  }
  return {rows,count,range,replace};
}
export type FindSource=ReturnType<typeof findSource>;
