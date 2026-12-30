import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {addSettings,parse} from "./docxSettingsXml";
import {sectionNodes,ensureSectionProperty,ensureEvenAndOdd} from "./docxPageXml";
import {patchStoryXml,type DocxStoryField} from "./docxIme";
import {validateStory,variant,type Kind,type Variant,type StoryDraft,type Scope} from "./docxHeaderFooter";
import {W,R,WP,child,children,attr,set,add,all,appendStory,hidePage} from "./docxHeaderContent";

const REL="http://schemas.openxmlformats.org/package/2006/relationships";
const CT="http://schemas.openxmlformats.org/package/2006/content-types";
const bodyPath="word/document.xml",relsPath="word/_rels/document.xml.rels",typesPath="[Content_Types].xml",settingsPath="word/settings.xml";
const kinds:Kind[]=["header","footer"];
const slots:Variant[]=["default","first","even"];
const enabled=(e?:Element)=>!!e&&!["0","off","false"].includes(attr(e,"val"));
const encode=(x:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(x));
const storyName=(kind:Kind)=>kind==="header"?"hdr":"ftr";
const pathOf=(name:string)=>"word/"+name;
const relsOf=(name:string)=>"word/_rels/"+name+".rels";
const fresh=(ns:string,name:string)=>document.implementation.createDocument(ns,name);
function relationship(doc:XMLDocument,type:string,target:string) {
  const root=doc.documentElement;
  const ids=new Set(Array.from(root.children,r=>r.getAttribute("Id")));
  let i=1;
  while (ids.has("rIdStory"+i)) i++;
  const id="rIdStory"+i;
  const r=root.appendChild(doc.createElementNS(REL,"Relationship"));
  r.setAttribute("Id",id);
  r.setAttribute("Type",R+"/"+type);
  r.setAttribute("Target",target);
  if (type==="hyperlink") r.setAttribute("TargetMode","External");
  return id;
}
function ref(s:Element|undefined,kind:Kind,type:Variant) {
  return children(s,kind+"Reference").find(e=>attr(e,"type")===type);
}
function contentWidth(s:Element|undefined,top:boolean) {
  const m=child(s,"pgMar");
  const width=Number(attr(child(s,"pgSz"),"w")||11906)-Number(attr(m,"left")||1440)-
    Number(attr(m,"right")||1440)-(top?0:Number(attr(m,"gutter")));
  if (!Number.isInteger(width)||width<3||width>31680) throw Error("해당 구역의 용지와 여백을 먼저 확인하세요.");
  return width;
}

export function headerSource(bytes:Uint8Array,changes:ReadonlyMap<DocxStoryField,string>) {
  const zip=readZipEntries(bytes);
  const doc=parse(zip.readEntryBytes(bodyPath)!,"document");
  const body=child(doc.documentElement,"body");
  const data=zip.readEntryBytes(settingsPath);
  const settings=data?parse(data,"settings"):undefined;
  const root=settings?.documentElement;
  if (!body||settings?.getElementsByTagNameNS(W,"documentProtection").length||
      ["permStart","sectPrChange","pPrChange"].some(k=>doc.getElementsByTagNameNS(W,k).length))
    throw Error("보호 문서 또는 구역 변경 이력이 있는 문서는 편집할 수 없습니다.");
  const sections=sectionNodes(body);
  if (sections.filter(Boolean).length!==all(body,"sectPr").length) throw Error("중첩된 구역은 지원하지 않습니다.");
  const split=enabled(child(root,"evenAndOddHeaders"));
  const top=enabled(child(root,"gutterAtTop"));
  const info=sections.map(s=>({first:enabled(child(s,"titlePg")),width:contentWidth(s,top)}));
  const relations=zip.readEntryBytes(relsPath);
  const rels=relations?parse(relations,"Relationships",REL):fresh(REL,"Relationships");
  const targets=new Map(Array.from(rels.documentElement.children,r=>[r.getAttribute("Id"),r]));
  function filename(id:string,kind:Kind) {
    const r=targets.get(id);
    const name=r?.getAttribute("Target")?.replace(/^\/word\/|^\.\//,"")??"";
    if (!/^[^/\\:]+\.xml$/i.test(name)||!zip.entries.has(pathOf(name))||
        r?.getAttribute("Type")!==R+"/"+kind||r.getAttribute("TargetMode")==="External")
      throw Error("머리글·바닥글의 연결 경로를 확인하세요.");
    return name;
  }
  // Cache each chain once so splitting a long document stays linear.
  const chains=new Map<string,string[]>();
  function effective(i:number,kind:Kind,type:Variant) {
    const key=kind+":"+type;
    let chain=chains.get(key);
    if (!chain) {
      let last="";
      chain=sections.map(s=>{
        const node=ref(s,kind,type);
        if (node) {
          last=node.getAttributeNS(R,"id")??"";
          if (!last) throw Error("구역 연결 정보가 없습니다.");
        }
        return last;
      });
      chains.set(key,chain);
    }
    return chain[i];
  }
  function original(i:number,kind:Kind,type:Variant) {
    const id=effective(i,kind,type);
    if (type==="even"&&!split&&!id || type==="first"&&!info[i].first) return effective(i,kind,"default");
    return id;
  }
  function read(id:string,kind:Kind) {
    if (!id) return fresh(W,"w:"+storyName(kind));
    const name=pathOf(filename(id,kind));
    let raw=zip.readEntryBytes(name)!;
    // The shared save path applies pending text changes to the original parts.
    // Apply them to detached copies here before new elements change run indices.
    if (changes.size && Array.from(changes.keys()).some(f=>f.part===name)) {
      raw=new TextEncoder().encode(patchStoryXml(name,new TextDecoder().decode(raw),changes));
    }
    return parse(raw,storyName(kind));
  }
  function describe(i:number,kind:Kind,scope:Scope) {
    const type=variant(scope),id=original(i,kind,type);
    const story=read(id,kind).documentElement;
    return {inherited:i>0&&!ref(sections[i],kind,type),empty:!id,
      text:all(story,"t").map(e=>e.textContent).join(" ").trim().slice(0,90),
      images:all(story,"drawing").length,tables:all(story,"tbl").length,
      fields:all(story,"fldSimple").length+all(story,"fldChar").filter(e=>attr(e,"fldCharType")==="begin").length,
      links:all(story,"hyperlink").map(e=>e.textContent?.trim().slice(0,45)||"링크")};
  }
  function createCopy(d:StoryDraft) {
    const {kind,index:i,action}=d;
    const type=variant(d.scope);
    if (!info[i]||!slots.includes(type)||!kinds.includes(kind)) throw Error("적용 범위를 확인하세요.");
    validateStory(d,info[i].width);
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
    if ((type==="even"||d.scope==="odd")&&!split&&action!=="remove"&&action!=="hide") {
      const s=settings?settings.cloneNode(true) as XMLDocument:addSettings(files);
      set(ensureEvenAndOdd(s.documentElement),"val",1);
      files[settingsPath]=encode(s);
    }
    const copy=doc.cloneNode(true) as XMLDocument,b=child(copy.documentElement,"body")!;
    const nodes=sectionNodes(b);
    const section=(n:number)=>nodes[n]??(nodes[n]=add(b,"sectPr"));
    const links=files[relsPath]?parse(files[relsPath],"Relationships",REL):fresh(REL,"Relationships");
    const types=parse(files[typesPath],"Types",CT);
    const used=new Set([...Object.keys(files),...Array.from(types.documentElement.children,e=>
      (e.getAttribute("PartName")??"").slice(1))].map(s=>s.toLowerCase()));
    function allocate(base:string,ext:string,mime:string) {
      let no=1;
      while (used.has(pathOf(base+no+ext).toLowerCase())||used.has(relsOf(base+no+ext).toLowerCase())) no++;
      const name=base+no+ext;
      used.add(pathOf(name).toLowerCase());
      const item=types.documentElement.appendChild(types.createElementNS(CT,"Override"));
      item.setAttribute("PartName","/"+pathOf(name));
      item.setAttribute("ContentType",mime);
      return name;
    }
    let serial=0;
    for (const e of copy.getElementsByTagNameNS(WP,"docPr")) serial=Math.max(serial,Number(e.getAttribute("id"))||0);
    for (const key of zip.entries.keys()) if (/^word\/(header|footer)\d+\.xml$/i.test(key)) {
      const story=parse(files[key],key.startsWith("word/header")?"hdr":"ftr");
      for (const e of story.getElementsByTagNameNS(WP,"docPr")) serial=Math.max(serial,Number(e.getAttribute("id"))||0);
    }
    const nextId=()=>++serial;
    function media() {
      const {format,bytes}=d.picture!;
      const name=allocate("media/headerImage","."+format,"image/"+format);
      files[pathOf(name)]=bytes;
      return name;
    }
    function detached(k:Kind,id:string,op:"copy"|"append"|"hide") {
      const story=read(id,k),el=story.documentElement;
      const old=id?files[relsOf(filename(id,k))]:undefined;
      const local=old?parse(old,"Relationships",REL):fresh(REL,"Relationships");
      if (op==="hide"&&!hidePage(el)) return "";
      for (const p of story.getElementsByTagNameNS(WP,"docPr")) p.setAttribute("id",String(nextId()));
      if (op==="append") appendStory(el,d,info[i].width,(t,v)=>relationship(local,t,v),media,nextId);
      if (!el.children.length) add(el,"p");
      const name=allocate(k,".xml","application/vnd.openxmlformats-officedocument.wordprocessingml."+k+"+xml");
      files[pathOf(name)]=encode(story);
      if (local.documentElement.children.length) files[relsOf(name)]=encode(local);
      return relationship(links,k,name);
    }
    function bind(n:number,k:Kind,t:Variant,id:string) {
      const s=section(n);
      let node=ref(s,k,t);
      if (!id) {node?.remove();return;}
      if (!node) {
        const after=Array.from(s.children).find(e=>e.localName!=="headerReference"&&(k==="header"||e.localName!=="footerReference"));
        node=s.insertBefore(copy.createElementNS(W,"w:"+k+"Reference"),after??null);
        set(node,"type",t);
      }
      node.setAttributeNS(R,"r:id",id);
    }
    // Pin the following section's old inherited value before changing this one.
    function replace(k:Kind,t:Variant,id:string) {
      if (i+1<nodes.length&&!ref(nodes[i+1],k,t)) {
        const old=effective(i,k,t);
        bind(i+1,k,t,old||detached(k,"","copy"));
      }
      bind(i,k,t,id);
    }
    if (action==="remove") {
      for (const t of slots) replace("header",t,detached("header","","copy"));
    } else if (action==="hide") {
      const ids=kinds.map(k=>original(i,k,"first"));
      const hidden=kinds.map((k,j)=>ids[j]?detached(k,ids[j],"hide"):"");
      if (!hidden.some(Boolean)) throw Error("첫 쪽 머리글과 바닥글에서 현재 쪽 번호 필드를 찾지 못했습니다.");
      kinds.forEach((k,j)=>{
        if (hidden[j]) replace(k,"first",hidden[j]);
        else if (!info[i].first) replace(k,"first",ids[j]||detached(k,"","copy"));
      });
      set(ensureSectionProperty(section(i),"titlePg"),"val",1);
    } else {
      if (!split&&(type==="even"||d.scope==="odd")) {
        // Preserve what previously appeared on even pages outside this edit.
        for (const [n] of nodes.entries()) for (const k of kinds) {
          if (!effective(n,k,"even")) {
            const old=effective(n,k,"default");
            if (old) bind(n,k,"even",old);
            else if (n>0&&ref(nodes[n-1],k,"even")) bind(n,k,"even",detached(k,"","copy"));
          }
        }
      }
      if (type==="first"&&!info[i].first) throw Error("첫 쪽 구분이 설정되지 않았습니다.");
      if (action==="previous"&&d.inherit) replace(kind,type,"");
      else replace(kind,type,detached(kind,original(i,kind,type),action==="previous"?"copy":"append"));
    }
    files[bodyPath]=encode(copy);
    files[relsPath]=encode(links);
    files[typesPath]=encode(types);
    return zipSync(files,{level:6});
  }
  return {info,split,describe,createCopy};
}
export type HeaderSource=ReturnType<typeof headerSource>;
