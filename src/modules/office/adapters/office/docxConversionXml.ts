import {zipSync} from "fflate";
import {readZipEntries,inspectOoxmlPackage} from "./ooxmlPackage.js";
import {W,attr,child,children,on,val} from "./docxTableXml";
import {parse} from "./docxSettingsXml";
import {previewHtml} from "./previewHtml";
import {paragraph,outline,decodeText,simpleRtf,type Block,type Encoding,type Paragraph} from "./docxConversion";

const part="word/document.xml",types="[Content_Types].xml";
const contentTypes="http://schemas.openxmlformats.org/package/2006/content-types";
const mime={
  docx:"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  dotx:"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
  docm:"application/vnd.ms-word.document.macroEnabled.main+xml"
};
type Zip=ReturnType<typeof readZipEntries>;
function xml(zip:Zip,path:string,root:string,ns=W) {
  const data=zip.readEntryBytes(path);
  if (!data||data.length>8*1024*1024) throw Error("문서 구성 요소가 없거나 읽기 한도를 넘었습니다.");
  return parse(data,root,ns);
}

function levels(zip:Zip) {
  const styles=zip.entries.has("word/styles.xml")?xml(zip,"word/styles.xml","styles").documentElement:undefined;
  const byId=new Map(children(styles,"style").map(s=>[attr(s,"styleId"),s]));
  function explicit(pr?:Element) {
    const value=val(pr,"outlineLvl");
    if (/^[0-9]$/.test(value)) return value==="9"?0:Number(value)+1;
  }
  return (p:Element)=>{
    const pr=child(p,"pPr");
    const direct=explicit(pr);
    if (direct!==undefined) return direct;
    let id=val(pr,"pStyle");
    const seen=new Set<string>();
    while (id&&!seen.has(id)&&seen.size<32) {
      seen.add(id);
      const style=byId.get(id);
      const inherited=explicit(child(style,"pPr"));
      if (inherited!==undefined) return inherited;
      for (const name of [id,val(style,"name")]) {
        const m=/^(?:heading|제목)\s*([1-9])$/i.exec(name);
        if (m) return Number(m[1]);
      }
      id=val(style,"basedOn");
    }
    return 0;
  };
}

// Only include visible document text, never instructions, deleted text, or embedded objects.
function paragraphText(p:Element) {
  let value="";
  for (const run of Array.from(p.getElementsByTagNameNS(W,"r"))) {
    const pr=child(run,"rPr");
    if (on(child(pr,"vanish"))||on(child(pr,"webHidden"))) continue;
    let parent=run.parentElement;
    while (parent&&parent!==p&&parent.namespaceURI===W&&["hyperlink","ins","smartTag","fldSimple","moveTo"].includes(parent.localName))
      parent=parent.parentElement;
    if (parent!==p) continue;
    for (const node of Array.from(run.children)) if (node.namespaceURI===W) {
      if (node.localName==="t") value+=node.textContent??"";
      if (node.localName==="tab") value+="\t";
      if (node.localName==="br"||node.localName==="cr") value+="\n";
    }
  }
  return value;
}

function readBody(zip:Zip) {
  const settings="word/settings.xml";
  if (zip.entries.has(settings)&&child(xml(zip,settings,"settings").documentElement,"documentProtection"))
    throw Error("보호 문서는 변환할 수 없습니다.");
  const body=child(xml(zip,part,"document").documentElement,"body");
  if (!body||body.getElementsByTagNameNS(W,"permStart").length) throw Error("본문이 없거나 편집 제한이 있습니다.");
  const level=levels(zip),blocks:Block[]=[];
  for (const item of Array.from(body.children)) {
    if (item.namespaceURI!==W) continue;
    if (item.localName==="p") {
      const value=paragraphText(item),heading=level(item);
      if (value.trim()||heading) blocks.push(paragraph(value,heading));
    } else if (item.localName==="tbl") {
      const rows=children(item,"tr");
      let headers=0;
      while (headers<rows.length&&on(child(child(rows[headers],"trPr"),"tblHeader"))) headers++;
      blocks.push({kind:"table",headers,rows:rows.map(r=>children(r,"tc").map(cell=>
        children(cell,"p").map(paragraphText).join("\n")))});
    }
    if (blocks.length>10000) throw Error("본문 항목 10,000개까지 검토할 수 있습니다.");
  }
  return {blocks,issues:outline(blocks)};
}

export function reviewDocument(bytes:Uint8Array) {
  return readBody(readZipEntries(bytes));
}
function checkCopy(data:Uint8Array) {
  const result=inspectOoxmlPackage(data,"docx");
  if (!result.ok||result.securityFlags.hasVbaMacros||result.securityFlags.hasOleObjects)
    throw Error("DOCX 사본의 구조와 외부 연결 또는 포함 개체를 확인하세요.");
  return data;
}

function openWord(bytes:Uint8Array,kind:keyof typeof mime) {
  const zip=readZipEntries(bytes,{maxTotalUncompressedBytes:32*1024*1024});
  const manifest=xml(zip,types,"Types",contentTypes);
  const main=Array.from(manifest.documentElement.children).filter(e=>e.getAttribute("PartName")==="/"+part);
  if (main.length!==1||main[0].getAttribute("ContentType")!==mime[kind])
    throw Error("확장자와 실제 Word 문서 종류가 다릅니다.");
  const {blocks}=readBody(zip);
  if (kind==="docm") {
    // Do not pass the package to the editor, inflate VBA, or rebuild a macro-bearing archive.
    return {blocks,copy:undefined,notice:"본문 읽기 전용 · 매크로는 실행하지 않습니다. VBA와 서명은 원본에만 보존하며 사본을 만들지 않습니다."};
  }
  const files:Record<string,Uint8Array>=Object.create(null);
  if (Array.from(manifest.documentElement.children).some(e=>/vba|macroenabled|activex|oleobject|digital-signature/i.test(e.getAttribute("ContentType")??"")))
    throw Error("매크로나 서명이 있는 템플릿은 변환할 수 없습니다.");
  for (const key of zip.entries.keys()) {
    if (/vbaProject|_xmlsignatures|\/(?:activeX|embeddings)\//i.test(key)) throw Error("포함 개체나 서명이 있는 템플릿입니다.");
    if (kind==="dotx") files[key]=zip.readEntryBytes(key)!;
  }
  if (kind==="dotx") {
    main[0].setAttribute("ContentType",mime.docx);
    files[types]=new TextEncoder().encode(new XMLSerializer().serializeToString(manifest));
  }
  return {blocks,copy:checkCopy(kind==="dotx"?zipSync(files,{level:6}):bytes),
    notice:"일반 본문 미리보기 · 템플릿의 서식과 구성 요소를 유지한 새 DOCX 사본을 저장합니다."};
}

function htmlParagraphs(source:string) {
  const template=document.createElement("template");
  template.innerHTML=previewHtml(source);
  const blocks:Paragraph[]=[];
  let text="";
  function flush(level=0) {
    if (text.trim()) blocks.push(paragraph(text.trim(),level));
    text="";
  }
  function walk(node:Node,depth:number) {
    if (depth>64) throw Error("HTML 중첩이 너무 깊습니다.");
    if (node.nodeType===Node.TEXT_NODE) {text+=node.textContent??"";return;}
    const tag=node.nodeName.toLowerCase();
    if (tag==="br") {text+="\n";return;}
    if (tag==="img") {text+=(node as Element).getAttribute("alt")??"";return;}
    const level=/^h[1-6]$/.test(tag)?Number(tag[1]):0;
    const separate=level||["p","div","li","section","article","blockquote","tr","td","th","pre","header","footer","main"].includes(tag);
    if (separate) flush();
    for (const item of Array.from(node.childNodes)) walk(item,depth+1);
    if (separate) flush(level);
  }
  walk(template.content,0);
  flush();
  return blocks;
}

async function createCopy(blocks:Paragraph[]) {
  if (!blocks.length||blocks.length>5000||!blocks.some(p=>p.value.trim())) throw Error("내용이 있는 5,000문단 이내의 파일을 선택하세요.");
  if (blocks.reduce((n,p)=>n+p.value.split(/[\t\n]/).length,0)>20000)
    throw Error("탭 또는 줄바꿈이 너무 많습니다.");
  const {Document,Paragraph,TextRun,Tab,Packer,HeadingLevel}=await import("docx");
  const levels=[HeadingLevel.HEADING_1,HeadingLevel.HEADING_2,HeadingLevel.HEADING_3,
    HeadingLevel.HEADING_4,HeadingLevel.HEADING_5,HeadingLevel.HEADING_6];
  const body=blocks.map(p=>new Paragraph({
    heading:p.level?levels[p.level-1]:undefined,
    children:p.value.split(/(\t|\n)/).map(s=>new TextRun(s==="\t"?{children:[new Tab()]}:s==="\n"?{break:1}:s))
  }));
  const blob=await Packer.toBlob(new Document({sections:[{children:body}]}));
  return checkCopy(new Uint8Array(await blob.arrayBuffer()));
}

export async function importDocument(file:File,encoding:Encoding) {
  const kind=file.name.split(".").pop()?.toLowerCase();
  const word=kind==="dotx"||kind==="docx"||kind==="docm";
  if (!file.size||file.size>(word?16:1)*1024*1024) throw Error("빈 파일이거나 크기 제한을 넘었습니다.");
  const bytes=new Uint8Array(await file.arrayBuffer());
  if (word) return openWord(bytes,kind);
  if (!kind||!["txt","rtf","html","htm"].includes(kind)) throw Error("지원하지 않는 확장자입니다.");
  const raw=decodeText(bytes,kind==="txt"?encoding:"utf-8");
  const html=kind==="html"||kind==="htm";
  const blocks=html?htmlParagraphs(raw):(kind==="rtf"?simpleRtf(raw):raw).split("\n").map(s=>paragraph(s));
  const notice=html?"제목과 텍스트만 가져옵니다. 스크립트·링크 동작·그림·서식과 표 구조는 제외합니다.":
    kind==="rtf"?"기본 RTF 텍스트만 가져옵니다. 글자 서식은 제외합니다.":encoding.toUpperCase()+" · 줄바꿈과 탭을 유지합니다.";
  return {blocks,notice,copy:await createCopy(blocks)};
}
