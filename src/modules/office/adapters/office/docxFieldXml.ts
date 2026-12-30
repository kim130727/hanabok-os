import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import type {Properties} from "./documentProperties";
import {parse} from "./docxSettingsXml";
import {W,part,children,child,attr,set,on} from "./docxTableXml";
const make=(p:Element,key:string)=>p.ownerDocument.createElementNS(W,"w:"+key);
const all=(p:Element,key:string)=>Array.from(p.getElementsByTagNameNS(W,key));
const locked=(e:Element)=>["true","1","on"].includes(attr(e,"fldLock"));
const preserve=(e:Element)=>e.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");

type Existing<T>={at:number;code:T;instruction:string;previous:string;node:Element;results:Element[]};
export function scan<T>(paras:Element[],parseCode:(instruction:string)=>T|undefined) {
  const found:Existing<T>[]=[];
  const blocked=new Set<number>();
  let depth=0;
  function add(at:number,node:Element,instruction:string,results:Element[]) {
    const code=parseCode(instruction);
    if (code!==undefined&&!locked(node)&&results.length)
      found.push({at,node,code,instruction:instruction.trim(),previous:results.map(e=>e.textContent).join(""),results});
  }
  paras.forEach((p,at)=>{
    if (depth||["del","ins","sdt","moveFrom","moveTo"].some(k=>all(p,k).length)) blocked.add(at);
    let field:{node:Element;instruction:string;separated:boolean;results:Element[]}|undefined;
    for (const e of Array.from(p.children)) {
      if (!depth&&e.namespaceURI===W&&e.localName==="fldSimple") {
        const safe=all(e,"*").every(c=>["r","rPr","t"].includes(c.localName)||c.parentElement?.localName==="rPr");
        if (safe&&!blocked.has(at)) add(at,e,attr(e,"instr"),all(e,"t"));
        continue;
      }
      if (e.namespaceURI!==W||e.localName!=="r") {
        if (depth||all(e,"fldChar").length) {field=undefined;blocked.add(at);}
        continue;
      }
      for (const c of Array.from(e.children)) {
        if (c.namespaceURI!==W) {field=undefined;continue;}
        if (c.localName==="fldChar") {
          const type=attr(c,"fldCharType");
          if (type==="begin") {
            field=depth===0?{node:c,instruction:"",separated:false,results:[]}:undefined;
            depth++;
          } else if (type==="separate"&&field&&!field.separated) field.separated=true;
          else if (type==="end"&&depth) {
            depth--;
            if (!depth&&field?.separated&&!blocked.has(at)) add(at,field.node,field.instruction,field.results);
            field=undefined;
          } else {field=undefined;blocked.add(at);}
        } else if (field&&c.localName!=="rPr") {
          if (c.localName==="instrText"&&!field.separated) field.instruction+=c.textContent??"";
          else if (c.localName==="t"&&field.separated) field.results.push(c);
          else field=undefined;
        }
      }
    }
    if (depth) blocked.add(at);
  });
  return {found:found.filter(f=>!blocked.has(f.at)),blocked};
}

export function fieldDocument<T>(bytes:Uint8Array,model:Properties,parseCode:(instruction:string)=>T|undefined) {
  const zip=readZipEntries(bytes),doc=parse(zip.readEntryBytes(part)!,"document");
  const body=child(doc.documentElement,"body"),settings=zip.readEntryBytes("word/settings.xml");
  const rules=settings?parse(settings,"settings").documentElement:undefined;
  if (!body||child(rules,"documentProtection")||on(child(rules,"trackRevisions"))||all(body,"permStart").length)
    throw Error("보호 또는 변경 추적 중인 문서는 필드를 편집할 수 없습니다.");
  const paras=children(body,"p");
  const {found,blocked}=scan(paras,parseCode);
  function copy(change:(target:Element,files:Record<string,Uint8Array>)=>void) {
    const copy=doc.cloneNode(true) as XMLDocument;
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const key of zip.entries.keys()) if (key!==part) files[key]=zip.readEntryBytes(key)!;
    change(child(copy.documentElement,"body")!,files);
    files[part]=new TextEncoder().encode(new XMLSerializer().serializeToString(copy));
    // The worker stamps dcterms:modified on every snapshot. Keep the saved properties
    // until the normal write path applies any pending user edits.
    if (files["docProps/core.xml"]) files["docProps/core.xml"]=new TextEncoder().encode(model.coreXml);
    return zipSync(files,{level:6});
  }
  function write(at:number,existing:number,instruction:string,value:string) {
    return copy(target=>{
      const rows=children(target,"p");
      if (existing!==-1) {
        const {node,results}=scan(rows,parseCode).found[existing];
        set(node,"dirty","true");
        results.forEach((e,i)=>{e.textContent=i?"":value;if (!i) preserve(e);});
      } else {
        const p=rows[at];
        const field=p.appendChild(make(p,"fldSimple"));
        set(field,"instr"," "+instruction+" ");
        set(field,"dirty","true");
        const t=field.appendChild(make(p,"r")).appendChild(make(p,"t"));
        preserve(t);t.textContent=value;
      }
    });
  }
  return {body,paras,found,blocked,write,copy,zip};
}

export function add(parent:Element,k:string,value?:string|number) {
  const e=parent.appendChild(parent.ownerDocument.createElementNS(W,"w:"+k));
  if (value!==undefined) set(e,"val",value);
  return e;
}
export function run(p:Element,label:string,size:number,bold:boolean) {
  const r=add(p,"r"),pr=add(r,"rPr");
  add(pr,"b",bold?1:0);
  add(pr,"sz",size*2);
  const t=add(r,"t");
  t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
  t.textContent=label;
}
export function wrap(rows:Element[],code:string,dirty:boolean) {
  const p=rows[0],end=rows[rows.length-1];
  const anchor=child(p,"pPr")!.nextSibling;
  const insert=()=>p.insertBefore(p.ownerDocument.createElementNS(W,"w:r"),anchor);
  const start=add(insert(),"fldChar");
  set(start,"fldCharType","begin");
  set(start,"dirty",dirty?"true":"false");
  const instr=add(insert(),"instrText");
  instr.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
  instr.textContent=" "+code+" ";
  set(add(insert(),"fldChar"),"fldCharType","separate");
  set(add(add(end,"r"),"fldChar"),"fldCharType","end");
}

export function paragraphPages(canvas:HTMLElement) {
  const pages=new Map<number,{page:number;value:string}>();
  for (const node of canvas.querySelectorAll<HTMLElement>(".layout-page-content > [data-block-id]")) {
    const id=/^body:p(\d+)$/.exec(node.dataset.blockId??"");
    if (!id) continue;
    const i=Number(id[1]),page=Number(node.closest<HTMLElement>(".layout-page-mirror")?.dataset.pageIndex)+1;
    if (!pages.has(i)&&page>0) pages.set(i,{page,value:node.textContent??""});
  }
  const normalize=(s:string)=>s.normalize().replace(/\s/g,"");
  return (i:number,label:string)=>{
    const block=pages.get(i);
    const page=block&&normalize(block.value).includes(normalize(label))?String(block.page):"?";
    return page;
  };
}
