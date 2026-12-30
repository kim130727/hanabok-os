const W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));

export function parse(bytes:Uint8Array,root:string,ns=W) {
  const data=new TextDecoder("utf-8",{fatal:true}).decode(bytes);
  if (/<!DOCTYPE/i.test(data)) throw Error("지원하지 않는 문서 구조입니다.");
  const doc=new DOMParser().parseFromString(data,"application/xml");
  if (doc.querySelector("parsererror") || doc.documentElement.localName!==root || doc.documentElement.namespaceURI!==ns)
    throw Error("문서의 "+root+" 구조를 확인하세요.");
  return doc;
}

type Files=Record<string,Uint8Array>;
export function addSettings(files:Files) {
  return addWordPart(files,"settings");
}
export function addWordPart(files:Files,kind:"settings"|"styles"|"comments"|"glossaryDocument") {
  const glossary=kind==="glossaryDocument";
  const target=glossary?"glossary/document.xml":kind+".xml";
  const path="word/"+target;
  const relPath="word/_rels/document.xml.rels";
  const ctPath="[Content_Types].xml";
  const relNs="http://schemas.openxmlformats.org/package/2006/relationships";
  const ctNs="http://schemas.openxmlformats.org/package/2006/content-types";
  const relType="http://schemas.openxmlformats.org/officeDocument/2006/relationships/"+kind;
  const rels=files[relPath]?parse(files[relPath],"Relationships",relNs):document.implementation.createDocument(relNs,"Relationships");
  const types=parse(files[ctPath],"Types",ctNs);
  const links=Array.from(rels.documentElement.children);
  if (links.some(e=>e.getAttribute("Type")===relType) ||
      Array.from(types.documentElement.children).some(e=>e.getAttribute("PartName")==="/"+path))
    throw Error("기존 문서 구성 요소 연결을 확인하세요.");
  const prefix=kind==="styles"?"rIdStyles":glossary?"rIdGlossary":kind==="settings"?"rIdSettings":"rIdComments";
  let i=1;
  while (links.some(e=>e.getAttribute("Id")===prefix+i)) i++;
  const rel=rels.createElementNS(relNs,"Relationship");
  rel.setAttribute("Id",prefix+i);
  rel.setAttribute("Target",target);
  rel.setAttribute("Type",relType);
  rels.documentElement.appendChild(rel);
  const type=types.createElementNS(ctNs,"Override");
  type.setAttribute("PartName","/"+path);
  type.setAttribute("ContentType","application/vnd.openxmlformats-officedocument.wordprocessingml."+(glossary?"document.glossary":kind)+"+xml");
  types.documentElement.appendChild(type);
  files[relPath]=encode(rels);
  files[ctPath]=encode(types);
  return document.implementation.createDocument(W,"w:"+kind);
}
