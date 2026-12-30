import type {Properties} from "./documentProperties";
import {add,fieldDocument} from "./docxFieldXml";
import {W,attr,child,children,on,set,text,val} from "./docxTableXml";
import {cloneWithoutIds} from "./docxTableTextXml";
import {check,duplicates,empty,freeId,lockValue,readLock,type Draft} from "./docxControls";
import {glossary,mappingStatus} from "./docxControlParts";

const hb="urn:hanabok:office:control:1",w15="http://schemas.microsoft.com/office/word/2012/wordml";
const mc="http://schemas.openxmlformats.org/markup-compatibility/2006";
const xmlNs="http://www.w3.org/2000/xmlns/";
const all=(p:Element,key:string)=>Array.from(p.getElementsByTagNameNS(W,key));
const props=(e:Element)=>child(e,"sdtPr");
const content=(e:Element)=>child(e,"sdtContent");
const ext=(p:Element|undefined,key:string)=>Array.from(p?.children??[]).find(e=>e.namespaceURI===w15&&e.localName===key);
const unsupported="이 구조는 원본을 보존하기 위해 보기만 지원합니다.";
function extension(p:Element,prefix:string,ns:string) {
  if (p.lookupNamespaceURI(prefix)&&p.lookupNamespaceURI(prefix)!==ns) throw Error("확장 네임스페이스가 충돌합니다.");
  p.setAttributeNS(xmlNs,"xmlns:"+prefix,ns);
  const tokens=(p.getAttributeNS(mc,"Ignorable")??"").split(/\s+/).filter(Boolean);
  if (!tokens.includes(prefix)) tokens.push(prefix);
  p.setAttributeNS(mc,"mc:Ignorable",tokens.join(" "));
}
function repeating(p:Element,key:string) {
  extension(p,"w15",w15);
  return p.appendChild(p.ownerDocument.createElementNS(w15,"w15:"+key));
}
function simple(container:Element) {
  const ps=children(container,"p"),p=ps[0]??container;
  if (ps.length&&(container.children.length!==1||all(p,"sectPr").length)) return false;
  return Array.from(p.children).every(e=>e.namespaceURI===W&&["pPr","r"].includes(e.localName))&&
    children(p,"r").length<=1&&children(p,"r").every(r=>Array.from(r.children).every(e=>
      e.namespaceURI===W&&["rPr","t"].includes(e.localName)))&&
    !["pPrChange","rPrChange","ins","del"].some(k=>all(container,k).length);
}
function fill(container:Element,value:string) {
  const p=child(container,"p")??container,r=child(p,"r")??add(p,"r");
  const nodes=children(r,"t"),first=nodes.shift()??add(r,"t");
  nodes.forEach(t=>t.remove());
  first.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
  first.textContent=value;
}
function metadata(pr:Element,d:Draft,id:string) {
  function property(key:string,value:string) {
    if (value) set(child(pr,key)??add(pr,key),"val",value);
    else child(pr,key)?.remove();
  }
  property("id",id);
  property("alias",d.alias.trim());
  property("tag",d.tag.trim());
  const lock=lockValue(d);
  property("lock",lock==="unlocked"?"":lock);
  if (d.initial||d.limit||d.required) extension(pr,"hb",hb);
  for (const [key,v] of [["default",d.initial],["limit",d.limit],["required",d.required?"1":""]]) {
    if (v) pr.setAttributeNS(hb,"hb:"+key,v);
    else pr.removeAttributeNS(hb,key);
  }
}
function controlNodes(body:Element) {
  return all(body,"sdt").filter(s=>!ext(props(s),"repeatingSectionItem"));
}
function readValues(s:Element,kind:Draft["kind"]) {
  const box=content(s)!;
  if (kind==="text") {
    if (!simple(box)) throw Error(unsupported);
    return [on(child(props(s),"showingPlcHdr"))?"":text(box)];
  }
  const items=children(box,"sdt");
  if (!items.length||items.length!==box.children.length||items.some(e=>{
    const pr=props(e),value=content(e);
    return !ext(pr,"repeatingSectionItem")||!value||!simple(value)||!child(value,"p")||
      child(pr,"lock")||child(pr,"temporary")||on(child(pr,"showingPlcHdr"))||child(pr,"dataBinding")||ext(pr,"dataBinding");
  })) throw Error(unsupported);
  return items.map(e=>text(content(e)!));
}
export function controlSource(bytes:Uint8Array,model:Properties,paraId:string|null) {
  const {body,paras,zip,copy,blocked}=fieldDocument(bytes,model,()=>undefined);
  const book=glossary(zip),mapping=mappingStatus(zip);
  const nodes=controlNodes(body);
  const ids=all(body,"sdt").map(e=>val(props(e),"id")).filter(Boolean);
  const seen=new Set<number>(),conflicts=new Set<number>();
  for (const id of ids.map(Number)) {
    if (seen.has(id)||!Number.isInteger(id)) conflicts.add(id);
    seen.add(id);
  }
  const tags=nodes.map(e=>val(props(e),"tag"));
  const current=paras.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  const fresh=empty(Math.max(0,current));
  const controls=nodes.map((s,target)=>{
    const pr=props(s),box=content(s),id=val(pr,"id"),alias=val(pr,"alias"),tag=tags[target];
    const section=ext(pr,"repeatingSection"),noResize=ext(section,"doNotAllowInsertDeleteSection");
    const binding=child(pr,"dataBinding")??ext(pr,"dataBinding");
    const draft:Draft={...empty(),target,alias,tag,kind:section?"repeat":"text",
      initial:pr?.getAttributeNS(hb,"default")??"",limit:pr?.getAttributeNS(hb,"limit")??"",
      required:pr?.getAttributeNS(hb,"required")==="1"};
    const name=val(child(pr,"placeholder"),"docPart");
    draft.placeholder=book.read(name)||(on(child(pr,"showingPlcHdr"))&&box?text(box):"");
    let issue="";
    try {
      if (binding) throw Error(mapping(binding)+" 기존 값과 연결을 유지합니다.");
      if (!pr||!box||!section&&!child(pr,"text")||child(pr,"temporary")||child(pr,"docPartObj")) throw Error(unsupported);
      if ([s,...all(s,"sdt")].some(e=>{const key=val(props(e),"id");return key&&conflicts.has(Number(key));})) throw Error("중복된 컨트롤 ID를 확인하세요.");
      for (let p=s.parentElement;p&&p!==body;p=p.parentElement) {
        if (p.namespaceURI!==W||!["p","tbl","tr","tc"].includes(p.localName)) throw Error(unsupported);
      }
      Object.assign(draft,readLock(val(pr,"lock")));
      draft.values=readValues(s,draft.kind);
    } catch(error) {issue=(error as Error).message;}
    return {draft,id,issue,resize:!noResize||["0","off","false"].includes(attr(noResize,"val")),
      label:(target+1)+". "+(alias||tag||"컨트롤")+(id?" · ID "+id:""),sample:box?text(box).slice(0,180):""};
  });
  function validate(d:Draft,remove=false) {
    const old=controls[d.target];
    if (d.target!==-1&&!old) throw Error("컨트롤을 선택하세요.");
    if (old?.issue) throw Error(old.issue);
    if (remove) {
      if (!old?.draft.allowDelete||old.draft.kind==="repeat") throw Error("삭제가 허용된 텍스트 컨트롤을 선택하세요.");
      return;
    }
    if (!old&&(!paras[d.at]||blocked.has(d.at)||child(child(paras[d.at],"pPr"),"sectPr")))
      throw Error("변경 기록이나 구역 경계가 없는 일반 문단을 선택하세요.");
    if (old&&(old.draft.kind!==d.kind||!old.resize&&old.draft.values.length!==d.values.length))
      throw Error("반복 항목 수를 변경할 수 없습니다.");
    if (old?.draft.readOnly&&d.placeholder!==old.draft.placeholder) throw Error("읽기 전용 자리 표시자입니다.");
    check(d,old?.draft);
  }
  function save(d:Draft,remove=false) {
    validate(d,remove);
    const nextId=freeId(ids),old=controls[d.target];
    return copy((root,files)=>{
      let s=controlNodes(root)[d.target];
      if (remove) {
        const box=content(s)!;
        if (on(child(props(s),"showingPlcHdr"))) fill(box,"");
        s.replaceWith(...Array.from(box.childNodes));
        return;
      }
      if (!s) {
        const p=children(root,"p")[d.at];
        s=root.ownerDocument.createElementNS(W,"w:sdt");
        if (d.kind==="text") p.appendChild(s);else p.after(s);
        add(s,"sdtPr");add(s,"sdtContent");
      }
      const pr=props(s)!,box=content(s)!,id=old?.id||nextId();
      metadata(pr,d,id);
      if (d.kind==="repeat") {
        if (!old) repeating(pr,"repeatingSection");
        const items=children(box,"sdt");
        items.slice(d.values.length).forEach(e=>e.remove());
        d.values.forEach((value,i)=>{
          let item=items[i];
          if (!item) {
            if (items[0]) {
              item=box.appendChild(cloneWithoutIds(items[0]));
              set(child(props(item),"id")??add(props(item)!,"id"),"val",nextId());
            } else {
              item=add(box,"sdt");
              const ip=add(item,"sdtPr");
              add(ip,"id",nextId());repeating(ip,"repeatingSectionItem");
              add(add(item,"sdtContent"),"p");
            }
          }
          if (value!==old?.draft.values[i]) fill(content(item)!,value);
        });
      } else {
        if (d.placeholder!==(old?.draft.placeholder??"")) {
          child(pr,"placeholder")?.remove();
          if (d.placeholder) add(add(pr,"placeholder"),"docPart",book.write(files,id,d.placeholder));
        }
        if (!old||d.values[0]!==old.draft.values[0]||d.placeholder!==old.draft.placeholder) {
          child(pr,"showingPlcHdr")?.remove();
          if (!d.values[0]&&d.placeholder) add(pr,"showingPlcHdr");
          fill(box,d.values[0]||d.placeholder);
        }
        if (!old) add(pr,"text");
      }
    });
  }
  return {fresh,controls,validate,save,duplicates:(d:Draft)=>duplicates(tags,d),
    paragraphs:paras.map((p,i)=>(i+1)+". "+(text(p).slice(0,34)||"본문 문단"))};
}
export type ControlSource=ReturnType<typeof controlSource>;
