import {zipSync} from "fflate";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";
import {addSettings,parse} from "./docxSettingsXml";
import {restrictFormatting} from "./styleDefaultsXml";
import {W,attr,child,children,on,part,set,text,val} from "./docxTableXml";
import {add} from "./docxFieldXml";
import {authorName,newIds} from "./docxRevisions";
import {modeOf,permissions,policy,validateRelease,validateText,type Mode,type State} from "./docxProtection";

const settings="word/settings.xml",rels="word/_rels/document.xml.rels";
const all=(p:Element,name:string)=>Array.from(p.getElementsByTagNameNS(W,name));
const encode=(d:Document)=>new TextEncoder().encode(new XMLSerializer().serializeToString(d));
const plainAttrs=(e:Element,names:string[])=>Array.from(e.attributes).every(a=>
  a.namespaceURI==="http://www.w3.org/2000/xmlns/"||a.namespaceURI===W&&names.includes(a.localName));
const only=(e:Element,names:string[])=>Array.from(e.children).every(n=>n.namespaceURI===W&&names.includes(n.localName));

function plainRun(p:Element) {
  const runs=children(p,"r"),run=runs[0];
  if (runs.length!==1||!only(run,["rPr","t"])||children(run,"t").length!==1||
    ["sectPr","pPrChange","rPrChange"].some(k=>all(p,k).length)) return;
  return run;
}
function regionOf(body:Element) {
  const starts=all(body,"permStart"),ends=all(body,"permEnd");
  if (!starts.length&&!ends.length) return;
  const start=starts[0],end=ends[0];
  if (starts.length!==1||ends.length!==1||attr(start,"edGrp")!=="everyone"||
    !/^\d+$/.test(attr(start,"id"))||attr(start,"id")!==attr(end,"id")||
    !plainAttrs(start,["id","edGrp"])||!plainAttrs(end,["id"])) return null;
  const p=start.parentElement!;
  const r=plainRun(p);
  if (p.parentElement!==body||p.localName!=="p"||!r||start.nextElementSibling!==r||
      r.nextElementSibling!==end||!only(p,["pPr","r","permStart","permEnd"])) return null;
  return {start,end,p,r};
}

function inspect(bytes:Uint8Array) {
  const zip=readZipEntries(bytes);
  const raw=zip.readEntryBytes(settings),s=raw?parse(raw,"settings"):undefined,root=s?.documentElement;
  const links=zip.readEntryBytes(rels);
  const targets=links?Array.from(parse(links,"Relationships","http://schemas.openxmlformats.org/package/2006/relationships").documentElement.children)
    .filter(e=>e.getAttribute("Type")?.endsWith("/settings")):[];
  const indirect=targets.length>1||targets.some(e=>!raw||resolveRelTarget(rels,e.getAttribute("Target")??"")!==settings);
  const pr=child(root,"documentProtection");
  const doc=parse(zip.readEntryBytes(part)!,"document"),body=child(doc.documentElement,"body");
  if (!body) throw Error("문서 본문을 확인하세요.");
  const region=regionOf(body);
  // Unknown protection metadata, credentials and identity-specific grants are opaque.
  const extra=indirect||!!child(root,"writeProtection")||
    !!root&&all(root,"documentProtection").length!==(pr?1:0)||
    !!pr&&(!plainAttrs(pr,["edit","formatting","enforcement"])||!!pr.children.length)||
    region===null||!!region&&(!pr||attr(pr,"edit")!=="readOnly");
  const state=policy(attr(pr,"edit"),attr(pr,"enforcement"),attr(pr,"formatting"),extra,
    region!==undefined,on(child(root,"trackRevisions")));
  if (state.range&&!state.active) {state.active=true;state.known=false;}
  return {state,zip,s,pr,doc,body,region};
}

export function protectionState(bytes:Uint8Array):State {
  try {return inspect(bytes).state;}
  catch {return {active:true,known:false,format:false,range:false,tracking:false};}
}
function formRun(s:Element) {
  const pr=child(s,"sdtPr"),box=child(s,"sdtContent");
  if (!pr||!box||!child(pr,"text")||!only(pr,["rPr","alias","tag","text","id","lock","placeholder","showingPlcHdr"])||
    !plainAttrs(pr,[])||!["","unlocked","sdtLocked"].includes(val(pr,"lock"))) return;
  const p=child(box,"p")??box;
  if (p!==box&&box.children.length!==1||!only(p,["r","pPr"])) return;
  return plainRun(p);
}
function targets(body:Element,access:ReturnType<typeof permissions>,region:ReturnType<typeof regionOf>) {
  const items:{label:string;run:Element;value:string;placeholder?:Element}[]=[];
  const paras=children(body,"p");
  for (const [i,p] of paras.entries()) {
    const run=plainRun(p);
    if (!run||!only(p,["pPr","r"])||!text(run).trim()) continue;
    if (access.apply||access.plain||access.tracked)
      items.push({label:(i+1)+"문단 · "+text(p).slice(0,30),run,value:text(run)});
  }
  if (access.region&&region) items.push({label:(paras.indexOf(region.p)+1)+"문단 · 모두에게 허용",run:region.r,value:text(region.r)});
  if (access.form) {
    for (const s of all(body,"sdt")) {
      const parent=s.parentElement!;
      if (parent!==body&&!(parent.parentElement===body&&parent.localName==="p")) continue;
      const run=formRun(s);
      if (!run) continue;
      const pr=child(s,"sdtPr"),placeholder=child(pr,"showingPlcHdr");
      items.push({label:(items.length+1)+". "+(val(pr,"alias")||val(pr,"tag")||"텍스트 양식"),
        run,value:on(placeholder)?"":text(run),placeholder});
    }
  }
  return items;
}
function fill(run:Element,value:string) {
  const t=child(run,"t")!;
  t.textContent=value;
  t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
}
function record(body:Element,run:Element,value:string,author:string) {
  const id=newIds(all(body,"*").map(e=>attr(e,"id")).filter(Boolean));
  const date=new Date().toISOString(),name=authorName(author);
  for (const k of ["del","ins"]) {
    if (k==="ins"&&!value) continue;
    const e=body.ownerDocument.createElementNS(W,"w:"+k);
    set(e,"id",id());set(e,"date",date);set(e,"author",name);
    const copy=e.appendChild(run.cloneNode(true)) as Element;
    if (k==="del") {
      const t=child(copy,"t")!;
      const del=add(copy,"delText");
      del.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
      del.textContent=t.textContent;
      t.remove();
    } else fill(copy,value);
    run.before(e);
  }
  run.remove();
}

export type ProtectionRequest=
  |{kind:"apply";mode:Mode;format:boolean;at:number}
  |{kind:"release";confirmed:boolean}
  |{kind:"change";at:number;value:string;author:string};
export function protectionSource(bytes:Uint8Array,host:boolean,coreXml?:string) {
  const {state,pr,body,region}=inspect(bytes);
  const access=permissions(state,host);
  access.apply&&=!pr;
  const fields=targets(body,access,region).map(({label,value})=>({label,value}));
  function save(req:ProtectionRequest) {
    const {zip,s,pr,doc,body,region}=inspect(bytes);
    const items=targets(body,access,region);
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const k of zip.entries.keys()) files[k]=zip.readEntryBytes(k)!;
    if (req.kind==="apply") {
      if (!access.apply||pr||!modeOf(req.mode)) throw Error("보호 설정을 적용할 수 없습니다.");
      const settingsDoc=s??addSettings(files);
      restrictFormatting(settingsDoc);
      const protection=child(settingsDoc.documentElement,"documentProtection")!;
      set(protection,"edit",req.mode);
      if (!req.format&&req.mode!=="none") protection.removeAttributeNS(W,"formatting");
      if (req.mode==="trackedChanges") {
        let track=child(settingsDoc.documentElement,"trackRevisions");
        if (!track) {
          track=settingsDoc.createElementNS(W,"w:trackRevisions");
          (child(settingsDoc.documentElement,"doNotTrackMoves")??child(settingsDoc.documentElement,"doNotTrackFormatting")??protection).before(track);
        }
        set(track,"val","1");
      }
      if (req.at!==-1) {
        const item=items[req.at];
        if (req.mode!=="readOnly"||!item||state.tracking) throw Error("허용할 일반 문단을 선택하세요.");
        const start=doc.createElementNS(W,"w:permStart"),end=doc.createElementNS(W,"w:permEnd");
        set(start,"edGrp","everyone");set(start,"id",1);set(end,"id",1);
        item.run.before(start);item.run.after(end);
        files[part]=encode(doc);
      }
      files[settings]=encode(settingsDoc);
      if (coreXml&&files["docProps/core.xml"]) files["docProps/core.xml"]=new TextEncoder().encode(coreXml);
    } else if (req.kind==="release") {
      validateRelease(access.release&&!!pr&&!!s,req.confirmed);
      pr!.remove();
      files[settings]=encode(s!);
      if (region) {
        region.start.remove();region.end.remove();
        files[part]=encode(doc);
      }
    } else {
      const item=items[req.at];
      if (!(access.tracked||access.plain||access.form||access.region)||!item||req.value===item.value)
        throw Error("허용된 항목의 내용을 변경하세요.");
      validateText(req.value);
      if (access.tracked) record(body,item.run,req.value,req.author);
      else {item.placeholder?.remove();fill(item.run,req.value);}
      files[part]=encode(doc);
    }
    return zipSync(files,{level:6});
  }
  return {state,access,fields,save};
}
export type ProtectionSource=ReturnType<typeof protectionSource>;
