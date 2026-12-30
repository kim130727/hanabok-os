import {resolveRelTarget,type readZipEntries} from "./ooxmlPackage.js";
import {parse,addWordPart} from "./docxSettingsXml";
import {attr,child,children,text,val} from "./docxTableXml";
import {add} from "./docxFieldXml";

type Zip=ReturnType<typeof readZipEntries>;
const relNs="http://schemas.openxmlformats.org/package/2006/relationships";
const relPath="word/_rels/document.xml.rels";
const ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml";
function links(zip:Zip,path:string,type:string) {
  const bytes=zip.readEntryBytes(path);
  if (!bytes) return [];
  return Array.from(parse(bytes,"Relationships",relNs).documentElement.children)
    .filter(e=>e.getAttribute("Type")?.endsWith("/"+type)&&e.getAttribute("TargetMode")!=="External")
    .map(e=>resolveRelTarget(path,e.getAttribute("Target")??""));
}
function xmlStores(zip:Zip) {
  const result=new Map<string,string>();
  for (const name of links(zip,relPath,"customXml")) {
    const rel=name.replace(/([^/]+)$/,"_rels/$1.rels");
    for (const props of links(zip,rel,"customXmlProps")) {
      const data=zip.readEntryBytes(props);
      if (!data) continue;
      const id=parse(data,"datastoreItem",ds).documentElement.getAttributeNS(ds,"itemID")?.toLowerCase();
      if (id) result.set(id,result.has(id)?"":name);
    }
  }
  return result;
}
export function mappingStatus(zip:Zip) {
  let stores:Map<string,string>|undefined;
  return (binding:Element)=>{
    const id=attr(binding,"storeItemID"),xpath=attr(binding,"xpath");
    if (!id||!xpath) return "XML 매핑의 식별자 또는 경로가 없습니다.";
    try {
      stores??=xmlStores(zip);
      const name=stores.get(id.toLowerCase()),data=name&&zip.readEntryBytes(name);
      if (!data) return "XML 매핑 원본을 찾을 수 없습니다.";
      // Evaluate only simple absolute child paths and optional numeric positions.
      if (xpath.length>512||!/^(?:\/(?:[\w.-]+:)?[\w.-]+(?:\[\d+\])?)+(?:\/@(?:[\w.-]+:)?[\w.-]+)?$/u.test(xpath))
        return "복합 XML 경로는 확인할 수 없습니다.";
      const source=new TextDecoder("utf-8",{fatal:true}).decode(data);
      if (/<!DOCTYPE/i.test(source)) return "지원하지 않는 XML 구조입니다.";
      const doc=new DOMParser().parseFromString(source,"application/xml");
      if (doc.querySelector("parsererror")) return "XML 매핑 원본을 읽을 수 없습니다.";
      const ns=new Map<string,string>();
      for (const match of attr(binding,"prefixMappings").matchAll(/xmlns:([\w.-]+)\s*=\s*(['"])(.*?)\2/g)) ns.set(match[1],match[3]);
      const hit=doc.evaluate(xpath,doc,prefix=>ns.get(prefix??"")??null,XPathResult.FIRST_ORDERED_NODE_TYPE,null);
      return hit.singleNodeValue?"XML 원본에 연결되어 있습니다.":"XML 매핑 경로에 값이 없습니다.";
    } catch {return "XML 매핑을 확인할 수 없습니다.";}
  };
}

export function glossary(zip:Zip) {
  const paths=links(zip,relPath,"glossaryDocument");
  const path=paths[0]??"word/glossary/document.xml";
  const data=zip.readEntryBytes(path);
  const original=data?parse(data,"glossaryDocument"):undefined;
  const parts=children(child(original?.documentElement,"docParts"),"docPart");
  const names=parts.map(e=>val(child(e,"docPartPr"),"name"));
  function read(name:string) {
    const body=child(parts[names.indexOf(name)],"docPartBody");
    return body?text(body):"";
  }
  function write(files:Record<string,Uint8Array>,id:string,placeholder:string) {
    if (paths.length>1||!!data!==!!paths.length) throw Error("기존 문서의 자리 표시자 연결을 확인하세요.");
    const doc=original?original.cloneNode(true) as XMLDocument:addWordPart(files,"glossaryDocument");
    const items=child(doc.documentElement,"docParts")??add(doc.documentElement,"docParts");
    let i=1,name="HanabokPlaceholder"+id;
    while (names.includes(name)) name="HanabokPlaceholder"+id+"_"+i++;
    const item=add(items,"docPart"),pr=add(item,"docPartPr");
    add(pr,"name",name);
    const category=add(pr,"category");
    add(category,"name","General");
    add(category,"gallery","default");
    add(add(pr,"types"),"type","placeholder");
    const t=add(add(add(add(item,"docPartBody"),"p"),"r"),"t");
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
    t.textContent=placeholder;
    files[path]=new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
    return name;
  }
  return {read,write};
}
