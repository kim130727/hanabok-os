import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {safeLink} from "./inputSafety.js";
import {parse} from "./docxSettingsXml";
import {W,part,children,child,attr,set,text,val,on} from "./docxTableXml";
import {checkFile,checkName,checkRange,emailTarget,fieldTarget,fold,replaceRuns,type Request} from "./docxReferences";

const R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PR="http://schemas.openxmlformats.org/package/2006/relationships";
const relPart="word/_rels/document.xml.rels";
const all=(e:Element|XMLDocument,key:string)=>Array.from(e.getElementsByTagNameNS(W,key));
const make=(e:Element,k:string)=>e.ownerDocument.createElementNS(W,"w:"+k);
const encode=(doc:XMLDocument)=>new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
const preserve=(e:Element)=>e.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");

type Link={name:string;kind:string;rename:(name:string)=>void;locked:boolean;field?:Element};
function links(root:Element) {
  const refs:Link[]=[],other:string[]=[];
  const stack:{begin:Element;runs:Element[];result:boolean}[]=[];
  let incomplete=false;
  function field(node:Element,parts?:Element[]) {
    const runs=parts?.map(e=>e.textContent??"");
    const code=runs?.join("")??attr(node,"instr");
    const match=fieldTarget(code);
    if (!match) {other.push(code);return;}
    refs.push({field:node,name:match.name,kind:match.kind,locked:["1","on","true"].includes(attr(node,"fldLock")),rename(name){
      const updated=match.replace(name);
      if (!parts||!runs) set(node,"instr",updated);
      else replaceRuns(runs,code,updated).forEach((v,i)=>{parts[i].textContent=v;preserve(parts[i]);});
    }});
  }
  for (const e of all(root,"*")) {
    if (e.localName==="hyperlink"&&attr(e,"anchor")&&!e.hasAttributeNS(R,"id"))
      refs.push({name:attr(e,"anchor"),kind:"링크",locked:false,rename:name=>set(e,"anchor",name)});
    if (e.localName==="fldSimple") field(e);
    if (e.localName==="instrText") {
      const frame=stack.at(-1);
      if (frame&&!frame.result) frame.runs.push(e);
      else incomplete=true;
    }
    if (e.localName!=="fldChar") continue;
    const type=attr(e,"fldCharType");
    if (type==="begin") stack.push({begin:e,runs:[],result:false});
    else if (type==="separate"&&stack.length) stack[stack.length-1].result=true;
    else if (type==="end"&&stack.length) {
      const frame=stack.pop()!;
      field(frame.begin,frame.runs);
    } else incomplete=true;
  }
  return {refs,other,incomplete:incomplete||!!stack.length};
}

function index(body:Element) {
  const nodes=all(body,"*"),paras=children(body,"p");
  const position=new Map(nodes.map((e,i)=>[e,i]));
  const ends=new Map<string,Element>(),names=new Set<string>(),ids=new Set<string>();
  for (const end of all(body,"bookmarkEnd")) {
    const id=attr(end,"id");
    if (ends.has(id)) throw Error("북마크 끝 번호가 중복됩니다.");
    ends.set(id,end);
  }
  const bookmarks=all(body,"bookmarkStart").map(open=>{
    const id=attr(open,"id"),name=attr(open,"name"),close=ends.get(id);
    if (!close||!name||!id||ids.has(id)||names.has(fold(name))||position.get(close)!<=position.get(open)!)
      throw Error("북마크 이름과 시작·끝 번호를 확인하세요.");
    names.add(fold(name));ids.add(id);
    return {open,close,name,start:position.get(open)!,end:position.get(close)!};
  });
  if (ends.size!==ids.size) throw Error("시작이 없는 북마크가 있습니다.");
  const fields=links(body);
  const broken=fields.refs.filter(r=>!names.has(fold(r.name))).map(r=>r.kind+" · "+r.name);
  function range(first:number,last:number) {
    if (!paras[first]||!paras[last]||first>last) throw Error("시작 문단과 마지막 문단을 확인하세요.");
    const start=position.get(paras[first])!;
    const end=position.get(paras[last])!+all(paras[last],"*").length+0.5;
    checkRange(start,end,bookmarks);
    if (nodes.slice(start,Math.ceil(end)).some(e=>["del","moveFrom","sdt","tbl"].includes(e.localName)))
      throw Error("삭제 기록, 콘텐츠 컨트롤 또는 표가 없는 범위를 선택하세요.");
  }
  function create(first:number,last:number,name:string) {
    range(first,last);
    const p=paras[first],open=make(p,"bookmarkStart"),close=make(p,"bookmarkEnd");
    let id=0;
    while (ids.has(String(id))) id++;
    set(open,"id",id);set(open,"name",name);set(close,"id",id);
    p.insertBefore(open,child(p,"pPr")?.nextSibling??p.firstChild);
    paras[last].appendChild(close);
  }
  return {nodes,paras,bookmarks,names,fields,broken,range,create};
}

function headingStyles(styles:XMLDocument|undefined) {
  const ids=new Set<string>();
  for (const s of styles?all(styles,"style"):[]) {
    const level=val(child(s,"pPr"),"outlineLvl");
    if (/^[0-8]$/.test(level)||/^(?:heading|제목)\s*[1-9]$/i.test(val(s,"name"))) ids.add(attr(s,"styleId"));
  }
  return (p:Element)=>{
    const props=child(p,"pPr"),style=val(props,"pStyle");
    const level=val(props,"outlineLvl");
    return !!text(p).trim()&&(level?/^[0-8]$/.test(level):ids.has(style)||/^Heading[1-9]$/i.test(style));
  };
}

function noteNumbers(doc:XMLDocument,settings:XMLDocument|undefined,notes:XMLDocument|undefined) {
  const valid=new Set(notes?all(notes,"footnote").map(n=>attr(n,"id")):[]);
  const props=[...all(doc,"footnotePr"),...(settings?all(settings,"footnotePr"):[])];
  const numbers=new Map<Element,string>();
  if (props.some(p=>val(p,"numStart")&&val(p,"numStart")!=="1"||
    val(p,"numFmt")&&val(p,"numFmt")!=="decimal"||val(p,"numRestart")&&val(p,"numRestart")!=="continuous")) return numbers;
  const refs=all(doc,"footnoteReference");
  if (refs.some(r=>!valid.has(attr(r,"id"))||r.hasAttributeNS(W,"customMarkFollows"))) return numbers;
  refs.forEach((r,i)=>numbers.set(r,String(i+1)));
  return numbers;
}

function appendLink(p:Element,label:string,target:string,rels?:XMLDocument) {
  const link=make(p,"hyperlink");
  if (rels) {
    const used=new Set(Array.from(rels.documentElement.children,e=>e.getAttribute("Id")));
    let id=1;
    while (used.has("rId"+id)) id++;
    const rel=rels.createElementNS(PR,"Relationship");
    rel.setAttribute("Id","rId"+id);
    rel.setAttribute("Type",R+"/hyperlink");
    rel.setAttribute("Target",target);
    rel.setAttribute("TargetMode","External");
    rels.documentElement.appendChild(rel);
    link.setAttributeNS(R,"r:id","rId"+id);
  } else set(link,"anchor",target);
  const run=link.appendChild(make(p,"r")),props=run.appendChild(make(p,"rPr"));
  set(props.appendChild(make(p,"color")),"val","1554A2");
  set(props.appendChild(make(p,"u")),"val","single");
  run.appendChild(make(p,"t")).textContent=label;
  p.appendChild(link);
}

export function referenceSource(bytes:Uint8Array,paraId:string|null,canvas:HTMLElement,total:number) {
  const zip=readZipEntries(bytes);
  function read(path:string,root:string) {
    const data=zip.readEntryBytes(path);
    return data?parse(data,root):undefined;
  }
  const doc=read(part,"document")!,body=child(doc.documentElement,"body");
  const settings=read("word/settings.xml","settings"),notes=read("word/footnotes.xml","footnotes");
  if (!body||settings&&all(settings,"documentProtection").length||all(doc,"permStart").length||
      settings&&on(child(settings.documentElement,"trackRevisions"))) throw Error("보호 또는 변경 추적 중인 문서는 참조를 편집할 수 없습니다.");
  const model=index(body),{paras,fields,names,bookmarks,nodes}=model;
  const blocked=fields.other.filter(code=>{
    const target=/^\s*HYPERLINK\s+(?:"([^"]+)"|(\S+))/i.exec(code);
    return target&&!safeLink(target[1]??target[2]);
  }).length;
  const others:ReturnType<typeof links>[]=[];
  for (const path of zip.entries.keys()) {
    const match=/^word\/(header|footer|footnotes|endnotes|comments)\d*\.xml$/i.exec(path);
    if (!match) continue;
    const root=read(path,match[1]==="header"?"hdr":match[1]==="footer"?"ftr":match[1])!.documentElement;
    others.push(links(root));
    for (const e of all(root,"bookmarkStart")) names.add(fold(attr(e,"name")));
  }
  const isHeading=headingStyles(read("word/styles.xml","styles"));
  const paragraphs=paras.map((p,i)=>({index:i,label:(i+1)+". "+(text(p).trim().slice(0,45)||"빈 문단"),heading:isHeading(p)}));
  const selected=paras.findIndex(p=>paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===paraId);
  const numbers=noteNumbers(doc,settings,notes);
  const mirrors=new Map<number,HTMLElement[]>();
  for (const block of canvas.querySelectorAll<HTMLElement>(".layout-page-content > [data-block-id]")) {
    const match=/^body:p(\d+)$/.exec(block.dataset.blockId??"");
    if (!match) continue;
    const i=Number(match[1]);
    const group=mirrors.get(i)??[];
    group.push(block);mirrors.set(i,group);
  }
  const customPages=all(doc,"pgNumType").some(e=>attr(e,"start")||attr(e,"fmt")&&attr(e,"fmt")!=="decimal");
  function results(target:typeof bookmarks[number]) {
    const content=nodes.slice(target.start+1,target.end);
    const note=content.filter(e=>e.localName==="footnoteReference");
    const value=content.map(e=>e.localName==="t"?e.textContent:e.localName==="p"||e.localName==="br"||e.localName==="tab"?" ":"").join("").trim();
    const p=target.open.parentElement!,i=paras.indexOf(p);
    const blocks=mirrors.get(i);
    const page=Number(blocks?.[0]?.closest<HTMLElement>(".layout-page-mirror")?.dataset.pageIndex);
    const normalize=(s:string)=>s.normalize().replace(/\s/g,"");
    const matches=blocks?.length===1&&normalize(blocks[0].textContent??"").includes(normalize(text(p)));
    return {REF:value,PAGEREF:!customPages&&matches&&page>=0&&page<total?String(page+1):"",
      NOTEREF:note.length===1?numbers.get(note[0])??"":""};
  }
  function preview(d:Request) {
    const {action,at,end,target,value,label}=d;
    if (action==="file") {
      const result=!value.startsWith("#")&&safeLink(value)?"웹 또는 이메일 링크입니다. 파일 연결은 만들지 않습니다.":checkFile(value);
      return blocked?"본문에 허용되지 않은 외부 링크 필드 "+blocked+"개가 있습니다. "+result:result;
    }
    if (action==="broken") return model.broken.length?"대상을 찾을 수 없는 참조 "+model.broken.length+"개":"끊어진 본문 참조가 없습니다.";
    if (fields.incomplete) throw Error("완성되지 않은 필드가 있습니다.");
    if ((action==="range"||action==="rename")&&fields.refs.some(r=>r.locked&&fold(r.name)===fold(value)))
      throw Error("잠긴 필드의 대상 이름입니다.");
    if (action==="range") {
      checkName(value,[...names]);
      model.range(at,end);
      return value+" · "+(at+1)+"~"+(end+1)+" 문단";
    }
    const mark=bookmarks.find(b=>b.name===target);
    if (action==="rename"||action==="remove") {
      if (!mark) throw Error("북마크를 선택하세요.");
      if (target.startsWith("_")||!paras.includes(mark.open.parentElement!)||!paras.includes(mark.close.parentElement!))
        throw Error("자동 생성 또는 본문 밖의 북마크는 변경할 수 없습니다.");
      const used=(r:Link)=>fold(r.name)===fold(target);
      const refs=fields.refs.filter(used);
      if (others.some(f=>f.incomplete||f.refs.some(used))||
          [fields,...others].some(f=>f.other.some(code=>fold(code).includes(fold(target))))||refs.some(r=>r.locked))
        throw Error("다른 영역 또는 지원하지 않는 필드가 참조하는 북마크입니다.");
      if (action==="remove") {
        if (refs.length) throw Error("연결된 참조 "+refs.length+"개를 먼저 해제하세요.");
        return "본문은 유지하고 북마크 표시만 삭제합니다.";
      }
      checkName(value,[...names]);
      return target+" → "+value+" · 연결된 참조 "+refs.length+"개 갱신";
    }
    if (!paras[at]||all(paras[at],"fldChar").length||all(paras[at],"del").length)
      throw Error("복합 필드나 삭제 기록이 없는 삽입 문단을 선택하세요.");
    if (action==="mail"||action==="heading") {
      if (/[\u0000-\u001f]/.test(label)||label.length>256) throw Error("표시 문구는 256자 이내로 입력하세요.");
      if (action==="mail") return emailTarget(value);
      if (!paragraphs[end]?.heading||end===at) throw Error("삽입 문단과 다른 제목을 선택하세요.");
      model.range(end,end);
      return text(paras[end]).trim();
    }
    if (!mark||!/^[\p{L}\p{N}_]+$/u.test(target)) throw Error("참조할 북마크를 선택하세요.");
    const pos=nodes.indexOf(paras[at])+all(paras[at],"*").length+0.5;
    if (mark.start<pos&&pos<mark.end) throw Error("북마크 범위 밖에 참조를 삽입하세요.");
    const result=results(mark)[action];
    if (!result) throw Error(action==="NOTEREF"?"일반 연속 번호 각주 한 개가 포함된 북마크를 선택하세요.":
      action==="PAGEREF"?"현재 화면에서 대상 문단의 쪽번호를 확인할 수 없습니다.":"텍스트가 있는 북마크를 선택하세요.");
    return result;
  }

  function save(d:Request) {
    const result=preview(d);
    const {action,at,end,target,value,label}=d;
    if (action==="file"||action==="broken") throw Error("확인 전용 기능입니다.");
    const copy=doc.cloneNode(true) as XMLDocument;
    const next=index(child(copy.documentElement,"body")!);
    const p=next.paras[at];
    const files:Record<string,Uint8Array>=Object.create(null);
    for (const key of zip.entries.keys()) files[key]=zip.readEntryBytes(key)!;
    if (action==="mail") {
      const rels=files[relPart]?parse(files[relPart],"Relationships",PR):document.implementation.createDocument(PR,"Relationships");
      appendLink(p,label.trim()||value,result,rels);
      files[relPart]=encode(rels);
    } else if (action==="heading") {
      let i=1;
      while (names.has("hbheading"+i)||fields.refs.some(r=>fold(r.name)==="hbheading"+i)) i++;
      const name="HBHeading"+i;
      next.create(end,end,name);
      appendLink(p,label.trim()||result,name);
    } else if (action==="range") next.create(at,end,value);
    else if (action==="remove"||action==="rename") {
      const mark=next.bookmarks.find(b=>b.name===target)!;
      if (action==="remove") {mark.open.remove();mark.close.remove();}
      else {
        set(mark.open,"name",value);
        for (const ref of next.fields.refs) if (fold(ref.name)===fold(target)) ref.rename(value);
      }
    } else {
      const field=p.appendChild(make(p,"fldSimple"));
      set(field,"instr"," "+action+" "+target+" \\h ");
      set(field,"dirty","true");
      field.appendChild(make(p,"r")).appendChild(make(p,"t")).textContent=result;
    }
    const after=index(child(copy.documentElement,"body")!);
    // A recreated target can resolve a missing field whose cached text is still an error.
    if ((action==="range"||action==="rename")&&after.broken.length<model.broken.length) {
      for (const ref of after.fields.refs)
        if (ref.field&&fold(ref.name)===fold(value)) set(ref.field,"dirty","true");
    }
    if (after.broken.some(item=>!model.broken.includes(item))) throw Error("새로 끊어진 참조가 있습니다.");
    files[part]=encode(copy);
    return zipSync(files,{level:6});
  }
  return {paragraphs,selected:selected<0?0:selected,targets:bookmarks.map(b=>b.name),broken:model.broken,preview,save};
}
export type ReferenceSource=ReturnType<typeof referenceSource>;
