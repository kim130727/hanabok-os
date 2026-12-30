import type {Properties} from "./documentProperties";
import {add,fieldDocument,paragraphPages,run,wrap} from "./docxFieldXml";
import {parse} from "./docxSettingsXml";
import {W,attr,child,children,on,set,text,val} from "./docxTableXml";
import {defaults,generate,leaders,readInstruction,type Draft,type Input,type Leader,type Row} from "./docxToc";

const tag="Hanabok.TOC.1";
const all=(p:Element,k:string)=>Array.from(p.getElementsByTagNameNS(W,k));
function entry(content:Element,d:Draft,row:Row,width:number) {
  const p=add(content,"p"),pr=add(p,"pPr"),format=d.formats[row.level-1];
  add(pr,"pStyle","TOC"+row.level);
  if (d.numbers) {
    const tab=add(add(pr,"tabs"),"tab","right");
    set(tab,"leader",d.leader);
    set(tab,"pos",width);
  }
  set(add(pr,"ind"),"left",format.indent*20);
  run(p,row.label,format.size,format.bold);
  if (d.numbers) {
    add(add(p,"r"),"tab");
    run(p,row.page,format.size,false);
  }
  return p;
}
function tocBlocks(body:Element) {
  return children(body,"sdt").filter(s=>val(child(s,"sdtPr"),"tag")===tag);
}
function readBlock(sdt:Element) {
  const content=child(sdt,"sdtContent");
  if (!content||child(child(sdt,"sdtPr"),"dataBinding")||child(child(sdt,"sdtPr"),"lock")||all(sdt,"fldChar").some(e=>["true","1","on"].includes(attr(e,"fldLock")))||
    Array.from(content.getElementsByTagNameNS("*","*")).some(e=>e.namespaceURI!==W||!["p","pPr","pStyle","tabs","tab","ind","r","rPr","b","sz","t","fldChar","instrText"].includes(e.localName)))
    throw Error("잠금 또는 추가 개체가 있는 목차는 변경할 수 없습니다.");
  const ps=children(content,"p"),code=all(content,"instrText").map(e=>e.textContent).join("");
  const marks=all(content,"fldChar").map(e=>attr(e,"fldCharType")).join(",");
  if (marks!==(code?"begin,separate,end":"")) throw Error("목차 필드의 시작과 끝을 확인하세요.");
  const options=code?readInstruction(code):{...defaults(),mode:"manual" as const};
  options.title=val(child(ps[0],"pPr"),"pStyle")==="TOCHeading"?text(ps.shift()!):"";
  const rows=ps.map(p=>{
    const pr=child(p,"pPr"),level=Number(/^TOC([1-9])$/.exec(val(pr,"pStyle"))?.[1]);
    if (!level) throw Error("목차 항목의 스타일을 확인하세요.");
    const tab=child(child(pr,"tabs"),"tab"),leader=attr(tab,"leader");
    if (Object.hasOwn(leaders,leader)) options.leader=leader as Leader;
    if (!code) options.numbers=!!tab;
    const runs=children(p,"r").filter(r=>!child(r,"fldChar")&&!child(r,"instrText"));
    const props=child(runs[0],"rPr");
    options.formats[level-1]={indent:Number(attr(child(pr,"ind"),"left"))/20,
      size:Number(val(props,"sz")||22)/2,bold:on(child(props,"b"))};
    const split=runs.findIndex(r=>child(r,"tab"));
    const label=runs.slice(0,split===-1?runs.length:split).map(text).join("");
    return {level,label,page:split===-1?"":runs.slice(split+1).map(text).join("")};
  });
  return {options,rows,ps};
}

function sources(paras:Element[],styles:Uint8Array|undefined,canvas:HTMLElement) {
  const defs=new Map<string,{name:string;level:number}>();
  if (styles) for (const s of children(parse(styles,"styles").documentElement,"style")) {
    if (attr(s,"type")!=="paragraph") continue;
    const id=attr(s,"styleId"),name=val(s,"name")||id;
    const depth=val(child(s,"pPr"),"outlineLvl");
    const heading=/^(?:heading|제목)\s*([1-9])$/i.exec(name)??/^Heading([1-9])$/i.exec(id);
    defs.set(id,{name,level:depth?Number(depth)+1:Number(heading?.[1]??0)});
  }
  const pageFor=paragraphPages(canvas);
  return paras.map((p,i):Input=>{
    const pr=child(p,"pPr"),id=val(pr,"pStyle"),def=defs.get(id);
    const depth=val(pr,"outlineLvl");
    const level=depth?Number(depth)+1:def?.level??Number(/^Heading([1-9])$/i.exec(id)?.[1]??0);
    const label=text(p).trim(),page=pageFor(i,label);
    const codes=all(p,"fldSimple").map(e=>attr(e,"instr"));
    let code="";
    for (const node of all(p,"*")) {
      if (node.localName==="instrText") code+=node.textContent;
      if (node.localName==="fldChar") {if (code) codes.push(code);code="";}
    }
    const sequences=codes.flatMap(s=>{
      const m=/^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(s);
      return m?[m[1]??m[2]]:[];
    });
    const excluded=/^TOC(?:Heading|[1-9])$/i.test(id)||["del","moveFrom","drawing"].some(k=>all(p,k).length);
    return {label,page,style:excluded?"":def?.name??id,level:excluded?0:level,sequences:excluded?[]:sequences};
  });
}

function tabWidth(body:Element,at:Element|undefined) {
  let section=child(body,"sectPr");
  for (let node=at;node;node=node.nextElementSibling??undefined) {
    const end=child(child(node,"pPr"),"sectPr");
    if (end) {section=end;break;}
  }
  const mar=child(section,"pgMar"),cols=child(section,"cols");
  const width=Number(attr(child(section,"pgSz"),"w")||11906)-Number(attr(mar,"left")||1440)-
    Number(attr(mar,"right")||1440)-Number(attr(mar,"gutter"));
  const n=Number(attr(cols,"num")||1);
  const w=Number(attr(child(cols,"col"),"w"))||Math.floor((width-(n-1)*Number(attr(cols,"space")||720))/n);
  if (!Number.isInteger(w)||w<=0) throw Error("구역의 문단 너비를 확인하세요.");
  return w;
}

export function tocSource(bytes:Uint8Array,model:Properties,canvas:HTMLElement,paraId:string|null) {
  const {paras,body,copy,zip,blocked}=fieldDocument(bytes,model,()=>undefined);
  const inputs=sources(paras,zip.readEntryBytes("word/styles.xml")??undefined,canvas);
  const existing=tocBlocks(body).map(sdt=>{
    try {return {...readBlock(sdt),issue:""};}
    catch(error) {return {options:defaults(),rows:[],ps:[],issue:(error as Error).message};}
  });
  const current=paras.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  function draft(target:number):Draft {
    const previous=existing[target];
    const rows=previous?.rows??[];
    return {...(previous?.options??defaults()),target,before:Math.max(0,current),only:0,
      manual:rows.map(r=>[r.level,r.label,r.page].join(" | ")).join("\n")};
  }
  function preview(d:Draft) {
    const previous=existing[d.target];
    if (d.target!==-1&&!previous) throw Error("수정할 목차를 선택하세요.");
    if (previous?.issue) throw Error(previous.issue);
    if (!previous&&(!Number.isInteger(d.before)||d.before<0||d.before>paras.length||blocked.has(d.before)))
      throw Error("변경 기록이나 복합 필드 밖의 문단을 선택하세요.");
    if (d.only&&previous?.options.mode!=="outline") throw Error("기존 자동 목차를 선택하세요.");
    return generate(d,inputs,previous?.rows??[]);
  }
  function save(d:Draft) {
    const {code,rows}=preview(d);
    return copy(root=>{
      const original=tocBlocks(root)[d.target];
      const before=original??children(root,"p")[d.before]??child(root,"sectPr")??null;
      const width=tabWidth(root,before??undefined);
      const sdt=add(root,"sdt"),props=add(sdt,"sdtPr");
      add(props,"alias",d.title||"목차");
      add(props,"tag",tag);
      if (code) add(add(props,"docPartObj"),"docPartGallery","Table of Contents");
      const content=add(sdt,"sdtContent");
      if (d.title) {
        const title=add(content,"p");
        add(add(title,"pPr"),"pStyle","TOCHeading");
        run(title,d.title,16,true);
      }
      const entries=rows.map(row=>{
        if (row.keep<0) return entry(content,d,row,width);
        const p=existing[d.target].ps[row.keep].cloneNode(true) as Element;
        for (const r of children(p,"r")) if (child(r,"fldChar")||child(r,"instrText")) r.remove();
        return content.appendChild(p);
      });
      if (code) wrap(entries,code,!d.only);
      root.insertBefore(sdt,before);
      original?.remove();
    });
  }
  return {draft,preview,save,paragraphs:inputs.map((p,i)=>(i+1)+". "+(p.label.slice(0,40)||"본문 문단")),
    styles:[...new Set(inputs.map(p=>p.style).filter(Boolean))],
    existing:existing.map((e,i)=>(i+1)+". "+(e.issue?"편집 제한":e.options.title||"목차")+" · "+e.rows.length+"개 항목")};
}
export type TocSource=ReturnType<typeof tocSource>;
