import {permissions} from "./docxProtection";
import {protectionState} from "./docxProtectionXml";
import {zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {parse,addWordPart} from "./docxSettingsXml";
import {W,part,attr,child,children,on,set,text} from "./docxTableXml";
import {add,cloneWithoutIds} from "./docxTableTextXml";
import {authorName,newIds} from "./docxRevisions";
import {boundaries,message,offsets,type CommentItem,type Draft} from "./docxComments";

const rels="word/_rels/document.xml.rels";
const relNs="http://schemas.openxmlformats.org/package/2006/relationships";
const commentRel="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const w14="http://schemas.microsoft.com/office/word/2010/wordml";
const w15="http://schemas.microsoft.com/office/word/2012/wordml";
const all=(e:Element,k:string)=>Array.from(e.getElementsByTagNameNS(W,k));
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const preserve=(e:Element)=>e.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
const markers=["commentRangeStart","commentRangeEnd","commentReference"];
const unsupported="필드, 개체 또는 변경 기록이 없는 일반 문단을 선택하세요.";

function blocks(body:Element) {
  const paragraphs=children(body,"p");
  const cells=children(body,"tbl").flatMap((table,t)=>children(table,"tr").flatMap((row,r)=>
    children(row,"tc").map((node,c)=>({node,label:"표 "+(t+1)+" · "+(r+1)+"행 "+(c+1)+"열"}))));
  return {paragraphs,cells};
}
function simple(p:Element) {
  return !["sectPr","pPrChange","rPrChange","ins","del","moveFrom","moveTo"].some(k=>all(p,k).length)&&
    Array.from(p.children).every(e=>e.namespaceURI===W&&["pPr","r","commentRangeStart","commentRangeEnd","proofErr","bookmarkStart","bookmarkEnd"].includes(e.localName))&&
    children(p,"r").every(r=>(!child(r,"commentReference")||!child(r,"t"))&&
      Array.from(r.children).every(e=>e.namespaceURI===W&&["t","rPr","commentReference"].includes(e.localName)));
}
function target({paragraphs,cells}:ReturnType<typeof blocks>,d:Draft) {
  if (d.mode==="cell") {
    const cell=cells[d.cell]?.node,ps=children(cell,"p");
    if (!cell||!ps.length||children(cell,"tbl").length||child(child(cell,"tcPr"),"vMerge")||
      Array.from(cell.children).some(e=>e.namespaceURI!==W||!["p","tcPr"].includes(e.localName))) throw Error("일반 표 셀을 선택하세요.");
    return {ps,start:0,end:text(ps[ps.length-1]).length};
  }
  const first=paragraphs[d.first],last=paragraphs[d.mode==="multi"?d.last:d.first];
  if (!first||!last) throw Error("본문 문단을 선택하세요.");
  const [start,end]=offsets(text(first),text(last),d);
  const ps=paragraphs.slice(d.first,(d.mode==="multi"?d.last:d.first)+1);
  if (ps.some((p,i)=>i&&ps[i-1].nextElementSibling!==p)) throw Error("표나 개체를 가로지를 수 없습니다.");
  return {ps,start,end};
}
function quote({ps,start,end}:ReturnType<typeof target>) {
  if (ps.some(p=>!simple(p))) throw Error(unsupported);
  return ps.map((p,i)=>text(p).slice(i?0:start,i===ps.length-1?end:undefined)).join("\n");
}

// Split only the text run crossing the boundary. Keep formatting, existing
// range markers and the order of every other run intact.
function boundary(p:Element,at:number,start=false) {
  let used=0;
  for (const r of children(p,"r")) {
    const size=text(r).length;
    if (!size) continue;
    if (used===at) return r;
    if (at<used+size) {
      const right=cloneWithoutIds(r);
      const dest=children(right,"t");
      let left=at-used;
      children(r,"t").forEach((t,i)=>{
        const str=t.textContent??"",n=Math.min(left,str.length);
        t.textContent=str.slice(0,n);dest[i].textContent=str.slice(n);
        preserve(t);preserve(dest[i]);left-=n;
      });
      r.after(right);
      return right;
    }
    used+=size;
    if (used===at&&!start) return r.nextElementSibling;
  }
  return null;
}
function insert(body:Element,d:Draft,id:string) {
  const range=target(blocks(body),d);
  quote(range);
  const {ps,start,end}=range,p=ps[0],last=ps[ps.length-1];
  const after=boundary(last,end);
  const reference=last.ownerDocument.createElementNS(W,"w:r");
  set(add(add(reference,"rPr"),"rStyle"),"val","CommentReference");
  set(add(reference,"commentReference"),"id",id);
  if (d.mode!=="point"&&(p!==last||start!==end)) {
    const before=boundary(p,start,true);
    const open=p.ownerDocument.createElementNS(W,"w:commentRangeStart");
    const close=p.ownerDocument.createElementNS(W,"w:commentRangeEnd");
    set(open,"id",id);set(close,"id",id);
    p.insertBefore(open,before);
    last.insertBefore(close,after);
  }
  last.insertBefore(reference,after);
}
type Spot={p:Element;offset:number;node:Element};
function scan(body:Element) {
  const {paragraphs,cells}=blocks(body);
  const labels=new Map<Element,string>();
  paragraphs.forEach((p,i)=>labels.set(p,"문단 "+(i+1)));
  for (const c of cells) for (const p of children(c.node,"p")) labels.set(p,c.label);
  const starts=new Map<string,Spot>(),ends=new Map<string,Spot>(),refs=new Map<string,Spot>();
  const duplicate=new Set<string>(),positions=new Map<Element,number>();
  let p=body,value="";
  for (const e of all(body,"*")) {
    if (e.localName==="p") {p=e;value+="\n";positions.set(p,value.length);}
    if (e.localName==="t") value+=e.textContent;
    const k=markers.indexOf(e.localName);
    if (k<0) continue;
    const map=[starts,ends,refs][k],id=attr(e,"id");
    if (map.has(id)) duplicate.add(id);
    map.set(id,{p,offset:value.length,node:e});
  }
  function locate(id:string) {
    const ref=refs.get(id),a=starts.get(id)??ends.get(id)??ref,b=ends.get(id)??a;
    if (!a||!b||!ref||duplicate.has(id)||a.offset>b.offset) return;
    const start=a.offset,end=b.offset;
    const where=(s:Spot)=>(labels.get(s.p)??"본문")+" · "+(boundaries(value.slice(positions.get(s.p),s.offset)).length-1)+"자 뒤";
    const location=where(a)+(start===end?" (삽입점)":" ~ "+where(b));
    return {anchor:{id,start,end},quote:value.slice(start,end),location};
  }
  return {locate,starts,ends,refs,duplicate};
}
function erase(body:Element,id:string) {
  const {starts,ends,refs,duplicate}=scan(body);
  const a=starts.get(id),b=ends.get(id),ref=refs.get(id);
  if (!a||!b||!ref||duplicate.has(id)||a.offset>=b.offset||a.node.parentElement!==a.p||b.node.parentElement!==b.p||
    a.p.parentElement!==b.p.parentElement||!(a.p.parentElement===body||a.p.parentElement?.localName==="tc")||
    ref.p!==b.p||ref.offset!==b.offset) throw Error("연속된 본문이나 셀 안의 댓글 범위만 삭제할 수 있습니다.");
  let active=false;
  for (let p:Element|null=a.p;p;p=p.nextElementSibling) {
    if (p.localName!=="p"||!simple(p)) throw Error(unsupported);
    for (const e of Array.from(p.children)) {
      if (e===a.node) active=true;
      if (e===b.node) {a.node.remove();b.node.remove();return;}
      if (active&&e.localName==="r") for (const t of children(e,"t")) t.remove();
    }
  }
  throw Error("댓글 범위를 확인하세요.");
}
type Selection={paraId:string|null;paragraphText:string;selectedText:string;before:string};
export function commentSource(bytes:Uint8Array,canEdit:boolean,selection:Selection|null,coreXml?:string,original?:Uint8Array) {
  const zip=readZipEntries(bytes);
  const doc=parse(zip.readEntryBytes(part)!,"document"),body=child(doc.documentElement,"body")!;
  const settings=zip.readEntryBytes("word/settings.xml");
  const rules=settings?parse(settings,"settings").documentElement:undefined;
  const commentsOnly=canEdit&&!!child(rules,"documentProtection")&&permissions(protectionState(bytes),canEdit).comment;
  const editable=commentsOnly||canEdit&&!child(rules,"documentProtection")&&!on(child(rules,"trackRevisions"))&&!all(body,"permStart").length;
  const relBytes=zip.readEntryBytes(rels);
  const links=relBytes?Array.from(parse(relBytes,"Relationships",relNs).documentElement.children):[];
  const targets=links.filter(e=>e.getAttribute("Type")===commentRel);
  if (targets.length>1||targets[0]?.getAttribute("TargetMode")==="External") throw Error("댓글 파일 연결을 확인하세요.");
  const path=targets.length?resolveRelTarget(rels,targets[0].getAttribute("Target")??""):"word/comments.xml";
  const raw=zip.readEntryBytes(path);
  if (!!raw!==!!targets.length) throw Error("댓글 파일과 문서 연결이 일치하지 않습니다.");
  const comments=raw?parse(raw,"comments"):undefined;
  const entries=children(comments?.documentElement,"comment");
  const ids=entries.map(c=>attr(c,"id")),anchors=scan(body);
  const idPool=[...ids,...anchors.starts.keys(),...anchors.ends.keys(),...anchors.refs.keys()];
  const para=(c:Element)=>all(c,"p").at(-1)?.getAttributeNS(w14,"paraId")?.toUpperCase()??"";
  const commentIds=new Map(entries.map(c=>[para(c),attr(c,"id")]));
  const parents=new Map<string,string>();
  const extLink=links.find(l=>l.getAttribute("Type")?.endsWith("/commentsExtended")&&l.getAttribute("TargetMode")!=="External");
  const ext=extLink?zip.readEntryBytes(resolveRelTarget(rels,extLink.getAttribute("Target")??"")):null;
  if (ext) {
    try {
      for (const node of parse(ext,"commentsEx",w15).getElementsByTagNameNS(w15,"commentEx")) {
        const parent=node.getAttributeNS(w15,"paraIdParent"),id=node.getAttributeNS(w15,"paraId");
        if (parent&&id) parents.set(id.toUpperCase(),commentIds.get(parent.toUpperCase())??"");
      }
    } catch { /* Unknown extensions stay opaque. */ }
  }
  const parentById=new Map(entries.map((c,i)=>[ids[i],parents.get(para(c))??""]));
  const list=entries.map((c,i):CommentItem=>{
    const id=ids[i],parent=parentById.get(id)??"";
    const seen=new Set([id]);
    let loc=anchors.locate(id),ancestor=parent;
    while (!loc&&ancestor&&!seen.has(ancestor)) {
      seen.add(ancestor);
      loc=anchors.locate(ancestor);
      ancestor=parentById.get(ancestor)??"";
    }
    return {id,parent,author:attr(c,"author"),date:attr(c,"date"),
      message:all(c,"p").map(text).join("\n"),location:"위치 정보 없음",quote:"",...loc,
      deletable:!commentsOnly&&!!loc&&!parent&&loc.anchor.end>loc.anchor.start&&anchors.starts.has(id)&&anchors.ends.has(id)};
  });
  const {paragraphs,cells}=blocks(body);
  const labels=paragraphs.map(text);
  let first=selection?paragraphs.findIndex((p,i)=>labels[i]===selection.paragraphText&&
    !!selection.paraId&&p.getAttributeNS(w14,"paraId")===selection.paraId):-1;
  if (first<0&&selection?.paragraphText&&labels.indexOf(selection.paragraphText)===labels.lastIndexOf(selection.paragraphText))
    first=labels.indexOf(selection.paragraphText);
  const selected=first>=0&&selection&&labels[first].startsWith(selection.before+selection.selectedText)?selection:null;
  const start=selected?boundaries(selected.before).length-1:0;
  const end=selected?boundaries(selected.before+selected.selectedText).length-1:0;
  if (first<0) first=Math.max(0,paragraphs.findIndex(simple));
  const draft:Draft={mode:end>start?"range":"point",first,last:first,start,end,cell:0,author:"",message:""};
  function save(d:Draft|string) {
    if (!editable||commentsOnly&&typeof d==="string") throw Error("보호 또는 변경 추적 중인 문서의 댓글은 변경할 수 없습니다.");
    if (new Set(ids.map(Number)).size!==ids.length||anchors.duplicate.size) throw Error("중복된 댓글 번호를 확인하세요.");
    if (original) {
      const prior=readZipEntries(original);
      for (const key of prior.entries.keys()) {
        if (!/^word\/(?:comments(?!\.xml$)|people).*\.xml$/i.test(key)) continue;
        const before=prior.readEntryBytes(key)!,now=zip.readEntryBytes(key);
        if (!now||now.length!==before.length||before.some((v,i)=>v!==now[i]))
          throw Error("편집 후 댓글 확장이 변경되었습니다. 원본의 댓글 연결을 확인하세요.");
      }
    }
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const k of zip.entries.keys()) files[k]=zip.readEntryBytes(k)!;
    const copy=doc.cloneNode(true) as XMLDocument,targetBody=child(copy.documentElement,"body")!;
    if (typeof d==="string") {
      if (!list.some(c=>c.id===d&&c.deletable)) throw Error("삭제할 댓글 범위를 다시 선택하세요.");
      erase(targetBody,d);
    }
    else {
      const author=authorName(d.author),value=message(d.message),id=newIds(idPool)();
      insert(targetBody,d,id);
      const notes=comments?comments.cloneNode(true) as XMLDocument:addWordPart(files,"comments");
      const c=add(notes.documentElement,"comment");
      set(c,"id",id);set(c,"author",author);set(c,"date",new Date().toISOString());
      for (const line of value.split("\n")) {
        const t=add(add(add(c,"p"),"r"),"t");
        preserve(t);t.textContent=line;
      }
      files[path]=encode(notes);
    }
    files[part]=encode(copy);
    if (coreXml&&files["docProps/core.xml"]) files["docProps/core.xml"]=new TextEncoder().encode(coreXml);
    return zipSync(files,{level:6});
  }
  return {draft,editable,list,save,labels,cells:cells.map(c=>c.label+" · "+text(c.node).slice(0,28)),
    preview:(d:Draft)=>quote(target({paragraphs,cells},d))};
}
export type CommentSource=ReturnType<typeof commentSource>;
