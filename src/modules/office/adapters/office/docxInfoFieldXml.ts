import {physicalSections,type PageMap} from "./docxPageFlow";
import type {Properties} from "./documentProperties";
import {child,text} from "./docxTableXml";
import {fieldDocument} from "./docxFieldXml";
import {pageCounts,parseCode,resolveField,type InfoCode,type Values} from "./docxInfoFields";

const cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
function readValues(model:Properties,filename:string):Values {
  const {values,extras,coreXml}=model;
  const [title,subject,author,by,created,modified,comments,keywords]=values;
  const core=new DOMParser().parseFromString(coreXml,"application/xml");
  const printed=core.getElementsByTagNameNS(cp,"lastPrinted")[0]?.textContent??"";
  const properties=[
    {name:"Title",label:"제목",value:title},{name:"Subject",label:"주제",value:subject},
    {name:"Author",label:"작성자",value:author},{name:"LastSavedBy",label:"마지막 저장자",value:by},
    {name:"Comments",label:"설명",value:comments},{name:"Keywords",label:"키워드",value:keywords},
    ...extras.filter(p=>/^(lpwstr|lpstr|bstr|i4|int|r8|bool)$/.test(p.type))
      .map(({name,value})=>({name,label:"사용자 지정 · "+name,value})),
  ];
  return {filename,title,subject,author,properties,CREATEDATE:created,SAVEDATE:modified,PRINTDATE:printed};
}

function sections(paras:Element[],canvas:HTMLElement,total:number,map?:PageMap) {
  let count=1;
  const indices=paras.map(p=>{
    const section=count;
    if (child(child(p,"pPr"),"sectPr")) count++;
    return section;
  });
  const physical=map&&physicalSections(map,total,indices,count);
  const pages=physical??Array.from(canvas.querySelectorAll<HTMLElement>(".canvas-page .layout-page-mirror"),mirror=>{
    const page=Number(mirror.dataset.pageIndex);
    const sections:number[]=[];
    for (const block of mirror.querySelectorAll<HTMLElement>(".layout-page-content > [data-block-id]")) {
      const id=/^body:p(\d+)$/.exec(block.dataset.blockId??"");
      if (id) sections.push(indices[Number(id[1])]);
    }
    if (!sections.length) sections.push(Number(mirror.dataset.sectionIndex)+1);
    return {page,sections};
  });
  const counts=count===1?[total]:pageCounts(count,total,pages);
  return indices.map(section=>({section,pages:counts[section-1]}));
}

export type Draft={at:number;code:InfoCode;existing:number};

export function infoFieldSource(bytes:Uint8Array,model:Properties,filename:string,paraId:string|null,canvas:HTMLElement,total:number,map?:PageMap) {
  const {paras,found,blocked,write}=fieldDocument(bytes,model,parseCode);
  const values=readValues(model,filename),layout=sections(paras,canvas,total,map);
  const paragraphs=paras.map((p,i)=>(i+1)+". "+(text(p).trim().slice(0,40)||"본문 문단")+" · "+layout[i].section+"구역");
  const selected=paras.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  function preview(d:Draft) {
    const current=found[d.existing];
    if (d.existing!==-1&&!current) throw Error("갱신할 필드를 선택하세요.");
    const at=current?.at??d.at;
    if (!paras[at]||blocked.has(at)) throw Error("변경 기록이나 복잡한 필드가 없는 본문 문단을 선택하세요.");
    const result=resolveField(current?.code??d.code,values,layout[at]);
    if (current&&!result.value) throw Error("속성 값이 없어 기존 결과를 유지합니다.");
    return {...result,instruction:current?.instruction??result.instruction};
  }
  function save(d:Draft) {
    const {instruction,value}=preview(d);
    return write(d.at,d.existing,instruction,value);
  }
  return {paragraphs,selected:Math.max(0,selected),properties:values.properties.map(({name,label})=>({name,label})),
    existing:found.map(({at,code,instruction,previous})=>({at,code,instruction,previous})),preview,save};
}
export type InfoFieldSource=ReturnType<typeof infoFieldSource>;
