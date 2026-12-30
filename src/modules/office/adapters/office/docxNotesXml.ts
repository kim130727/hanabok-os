import type {Properties} from "./documentProperties";
import {add,fieldDocument,paragraphPages} from "./docxFieldXml";
import {parse,addSettings} from "./docxSettingsXml";
import {W,attr,child,children,set,text,val} from "./docxTableXml";
import {ensureNoteSettings,sectionNodes} from "./docxPageXml";
import {defaults,keys,kinds,nextId,validate,type Draft,type Kind,type Special} from "./docxNotes";

const settingsPath="word/settings.xml";
const path=(kind:Kind)=>"word/"+kind+"s.xml";
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const all=(p:Element,k:string)=>Array.from(p.getElementsByTagNameNS(W,k));
const normal=(e:Element)=>["","normal"].includes(attr(e,"type"));
const byId=(p:Element,kind:string,id:string)=>children(p,kind).find(n=>attr(n,"id")===id);
const custom=(e:Element)=>["true","1","on"].includes(attr(e,"customMarkFollows"));
const locked=(e:Element)=>["sdt","ins","del","moveFrom","moveTo","permStart","pPrChange","rPrChange"].some(k=>all(e,k).length>0);
function insert(parent:Element,key:string,after:string[]) {
  const next=Array.from(parent.children).find(e=>after.includes(e.localName));
  return child(parent,key)??parent.insertBefore(parent.ownerDocument.createElementNS(W,"w:"+key),next??null);
}
function special(root:Element,props:Element,d:Draft,key:Special) {
  const {mode,value}=d[key];
  if (mode==="keep") return;
  const entries=children(root,d.kind);
  const matching=entries.filter(n=>attr(n,"type")===key);
  if (matching.length>1) throw Error("같은 종류의 구분선이 여러 개 있습니다.");
  const note=matching[0]??add(root,d.kind);
  if (!matching.length) {
    set(note,"type",key);
    set(note,"id",nextId(entries.map(n=>attr(n,"id"))));
  }
  const id=attr(note,"id");
  if (!byId(props,d.kind,id)) {
    if (children(props,d.kind).length>=3) throw Error("기존 구분선 연결을 확인하세요.");
    set(add(props,d.kind),"id",id);
  }
  const ps=children(note,"p");
  if (ps.length>1||Array.from(note.children).some(e=>e.namespaceURI!==W||e.localName!=="p"))
    throw Error("여러 문단이나 표가 있는 구분선은 변경할 수 없습니다.");
  const p=ps[0]??add(note,"p");
  for (const r of Array.from(p.children)) {
    if (r===child(p,"pPr")) continue;
    if (r.namespaceURI!==W||r.localName!=="r"||Array.from(r.children).some(e=>
      e.namespaceURI!==W||!["rPr","t","separator","continuationSeparator",d.kind+"Ref"].includes(e.localName)))
      throw Error("추가 개체가 있는 구분선은 변경할 수 없습니다.");
    if (!child(r,d.kind+"Ref")) r.remove();
    else for (const e of Array.from(r.children)) if (e.localName!=="rPr"&&e.localName!==d.kind+"Ref") e.remove();
  }
  if (mode==="native") add(add(p,"r"),key);
  if (mode==="text") add(add(p,"r"),"t").textContent=value.trim();
}

function setReference(body:Element,root:Element,d:Draft) {
  if (!d.align&&d.mark==="keep") return;
  const refs=all(body,d.kind+"Reference").filter(e=>attr(e,"id")===d.ref);
  const ref=refs[0],r=ref?.parentElement,p=r?.parentElement;
  const note=byId(root,d.kind,d.ref);
  if (refs.length!==1||!note||!normal(note)||!r||!p||r.localName!=="r"||p.localName!=="p"||
    p.parentElement!==body||locked(p)||all(p,"fldChar").length) throw Error("일반 본문의 독립된 주석 참조를 선택하세요.");
  const isCustom=custom(ref),symbol=child(r,"t");
  if (Array.from(r.children).some(e=>e!==ref&&e!==child(r,"rPr")&&!(isCustom&&e===symbol)))
    throw Error("다른 내용과 섞인 참조는 변경할 수 없습니다.");
  if (d.align) {
    const pr=child(r,"rPr")??r.insertBefore(r.ownerDocument.createElementNS(W,"w:rPr"),r.firstChild);
    set(insert(pr,"vertAlign",["rtl","cs","em","lang","eastAsianLayout","specVanish","oMath","rPrChange"]),"val",d.align);
  }
  if (d.mark==="keep"||d.mark==="auto"&&!isCustom) return;
  const first=children(child(note,"p"),"r")[0];
  const mark=child(first,isCustom?"t":"footnoteRef");
  if (!first||!mark||Array.from(first.children).some(e=>e!==mark&&e!==child(first,"rPr"))||
    isCustom&&(!symbol||symbol!==ref.nextElementSibling||symbol.textContent!==mark.textContent))
    throw Error("본문과 각주의 기호가 독립된 같은 형식이어야 합니다.");
  if (d.mark==="custom") {
    set(ref,"customMarkFollows","1");
    (symbol??add(r,"t")).textContent=d.symbol;
    if (!isCustom) mark.remove();
    (isCustom?mark:add(first,"t")).textContent=d.symbol;
  } else {
    ref.removeAttributeNS(W,"customMarkFollows");
    symbol!.remove();
    mark.remove();
    add(first,"footnoteRef");
  }
}

function setLayout(body:Element,props:Element,d:Draft) {
  function apply(pr:Element,global:boolean) {
    if (d.position&&(global||child(pr,"pos")))
      set(insert(pr,"pos",["numFmt","numStart","numRestart",d.kind]),"val",d.position);
    if (d.start&&(global||child(pr,"numStart")))
      set(insert(pr,"numStart",["numRestart",d.kind]),"val",d.start);
  }
  apply(props,true);
  for (const section of sectionNodes(body)) {
    const pr=child(section,d.kind+"Pr");
    if (pr) apply(pr,false);
  }
}

function setSplit(root:Element,d:Draft) {
  if (d.split) for (const note of children(root,"footnote").filter(normal)) {
    for (const p of children(note,"p")) {
      const pr=child(p,"pPr")??p.insertBefore(p.ownerDocument.createElementNS(W,"w:pPr"),p.firstChild);
      const leading=["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl"];
      for (const name of d.split==="keep"?["keepLines"]:["keepNext","keepLines","widowControl"]) {
        const next=Array.from(pr.children).find(e=>!leading.includes(e.localName)||leading.indexOf(e.localName)>leading.indexOf(name));
        const element=child(pr,name)??pr.insertBefore(p.ownerDocument.createElementNS(W,"w:"+name),next??null);
        set(element,"val",d.split==="keep"?1:0);
      }
    }
  }
}

// The renderer may place the entire footnote above the page bottom, even
// when that puts its first line outside the sheet. For the read-only view
// only, let the body paginator lay out the excess on the following page.
function previewOverflow(canvas:HTMLElement,body:Element,root:Element,allow:boolean) {
  let changed=false;
  for (const box of canvas.querySelectorAll<HTMLElement>('.layout-page-notes[data-note-kind="footnote"]')) {
    const sheet=box.closest<HTMLElement>(".layout-page-mirror");
    const height=sheet?.getBoundingClientRect().height??0;
    if (!height||box.getBoundingClientRect().height<=height*0.8) continue;
    const notes=box.querySelectorAll<HTMLElement>(".layout-note");
    for (const rendered of notes) {
      const id=rendered.dataset.noteId??"";
      const note=byId(root,"footnote",id);
      const anchor=all(body,"footnoteReference").find(e=>attr(e,"id")===id)?.parentElement?.parentElement;
      const p=child(note,"p");
      if (!note||!p||!anchor||anchor.parentElement!==body||children(note,"p").length!==1||
        Array.from(p.children).some(e=>e.localName!=="pPr"&&e.localName!=="r")||
        children(p,"r").some(r=>Array.from(r.children).some(e=>!["rPr","t","footnoteRef"].includes(e.localName)))) continue;
      if (!allow||["1","true","on"].includes(val(child(p,"pPr"),"keepLines"))) continue;
      const runs=Array.from(rendered.querySelectorAll<HTMLElement>(".layout-run-text"));
      const top=runs[0]?.getBoundingClientRect().top;
      const last=runs.findIndex(e=>e.getBoundingClientRect().bottom-top>height*0.48/notes.length);
      if (last<=0) continue;
      const value=text(p),tail=runs.slice(last).map(e=>e.textContent).join("");
      if (!tail||!value.endsWith(tail)) continue;
      let remaining=value.length-tail.length;
      const more=body.insertBefore(body.ownerDocument.createElementNS(W,"w:p"),anchor.nextSibling);
      add(add(more,"pPr"),"pageBreakBefore");
      const line=children(root,"footnote").find(n=>attr(n,"type")==="continuationSeparator");
      const prefix=add(more,"r");
      add(prefix,"t").textContent=(line&&text(line)||"──")+" 각주 계속";
      add(prefix,"br");
      for (const r of children(p,"r")) {
        const next=r.cloneNode(true) as Element;
        for (const ref of children(next,"footnoteRef")) ref.remove();
        const values=children(next,"t");
        children(r,"t").forEach((t,i)=>{
          const s=t.textContent??"",at=Math.min(s.length,remaining);
          remaining-=at;
          t.textContent=s.slice(0,at);
          values[i].textContent=s.slice(at);
          values[i].setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
        });
        if (text(next)) more.appendChild(next);
      }
      changed=true;
    }
  }
  return changed;
}

export function noteSource(bytes:Uint8Array,model:Properties,canvas:HTMLElement) {
  const {body,paras,copy,zip,blocked}=fieldDocument(bytes,model,()=>undefined);
  const ord=new Map(paras.map((p,i)=>[p,i]));
  const pageFor=paragraphPages(canvas),settings=zip.readEntryBytes(settingsPath);
  const original=settings?parse(settings,"settings"):undefined;
  function read(kind:Kind) {
    const bytes=zip.readEntryBytes(path(kind));
    if (!bytes) return;
    const root=parse(bytes,kind+"s").documentElement;
    const props=child(original?.documentElement,kind+"Pr");
    const entries=children(root,kind);
    const ids=new Map(entries.map(n=>[attr(n,"id"),n]));
    const refs=all(body,kind+"Reference").flatMap(ref=>{
      const id=attr(ref,"id"),note=ids.get(id);
      const p=ref.parentElement?.parentElement;
      const at=p?ord.get(p)??-1:-1;
      if (!note||!normal(note)||at<0||blocked.has(at)) return [];
      const label=text(paras[at]).trim();
      return [{id,page:label?pageFor(at,label):"?",label:text(note).trim().slice(0,40),
        symbol:custom(ref)?child(ref.parentElement!,"t")?.textContent??"":"",align:val(child(ref.parentElement!,"rPr"),"vertAlign")}];
    });
    const draft=defaults(kind,refs[0]?.id);
    for (const key of keys(kind)) {
      const n=entries.find(n=>attr(n,"type")===key);
      if (n) draft[key].value=text(n);
    }
    return {root,draft,refs,start:val(props,"numStart")||"1",position:val(props,"pos")||"pageBottom",
      count:entries.filter(normal).length};
  }
  const data={footnote:read("footnote"),endnote:read("endnote")};
  const available=(Object.keys(kinds) as Kind[]).filter(k=>data[k]);
  if (!available.length) throw Error("각주 또는 미주가 포함된 문서를 열어 주세요.");
  function build(d:Draft,preview:boolean) {
    let continued=false;
    validate(d);
    const source=data[d.kind];
    if (!source||locked(source.root)) throw Error("주석이 없거나 보호 또는 변경 기록을 포함하고 있습니다.");
    const root=source.root.cloneNode(true) as Element;
    nextId(children(root,d.kind).map(e=>attr(e,"id")));
    if ((d.mark!=="keep"||d.align)&&!source.refs.some(r=>r.id===d.ref)) throw Error("본문 참조를 확인하세요.");
    const bytes=copy((target,files)=>{
      const config=!!(d.start||d.position||keys(d.kind).some(key=>d[key].mode!=="keep"));
      if (config) {
        const doc=original?original.cloneNode(true) as XMLDocument:addSettings(files);
        const props=ensureNoteSettings(doc.documentElement,d.kind+"Pr");
        for (const key of keys(d.kind)) special(root,props,d,key);
        setLayout(target,props,d);
        files[settingsPath]=encode(doc);
      }
      setSplit(root,d);
      setReference(target,root,d);
      if (preview&&d.kind==="footnote") continued=previewOverflow(canvas,target,root,d.split!=="keep");
      if (continued||d.split||d.mark!=="keep"||keys(d.kind).some(k=>d[k].mode!=="keep"))
        files[path(d.kind)]=new TextEncoder().encode(new XMLSerializer().serializeToString(root));
    });
    return {bytes,continued};
  }
  return {data,available,save:(d:Draft)=>build(d,false).bytes,preview:(d:Draft)=>build(d,true)};
}
export type NoteSource=ReturnType<typeof noteSource>;
