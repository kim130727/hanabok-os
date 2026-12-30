import {zipSync} from "fflate";
import {readZipEntries} from "./ooxmlPackage.js";
import {parse} from "./docxSettingsXml";
import {W,part,child,children,attr,set,val,text,ensure} from "./docxTableXml";
import {add,cloneWithoutIds} from "./docxTableTextXml";
import {paragraphPages} from "./docxFieldXml";
import {authorName,mergeState,newIds,splitOffset,type Change,type Request} from "./docxRevisions";

const all=(p:Element,k:string)=>Array.from(p.getElementsByTagNameNS(W,k));
const props=["pPrChange","rPrChange","tblPrChange","trPrChange","tcPrChange"];
const tags=new Set(["ins","del","cellMerge","moveFrom","moveTo","cellIns","cellDel","sectPrChange","tblGridChange",...props]);
const name=(e:Element|null)=>e?.namespaceURI===W?e.localName:"";
const unsafe="기존 변경, 필드, 책갈피 또는 개체가 있는 범위는 처리할 수 없습니다.";
const complex=(p:Element)=>Array.from(p.getElementsByTagName("*")).some(e=>e.namespaceURI!==W||
  /Range(Start|End)$/.test(e.localName)||["sdt","drawing","object","pict","fldSimple","fldChar","sectPr","altChunk",
    "bookmarkStart","bookmarkEnd","commentReference","footnoteReference","endnoteReference","customXml"].includes(e.localName));
const changes=(p:Element)=>all(p,"*").filter(e=>tags.has(e.localName));
const oldText=(e:Element)=>all(e,"delText").map(n=>n.textContent).join("");
const labels:Record<string,string>={
  i:"기울임",b:"굵게",u:"밑줄",strike:"취소선",color:"글자색",sz:"글자 크기",rFonts:"글꼴",
  pStyle:"문단 스타일",rStyle:"문자 스타일",tblStyle:"표 스타일",jc:"맞춤",spacing:"간격",ind:"들여쓰기",
  tblW:"표 너비",tcW:"셀 너비",shd:"배경",gridSpan:"열 병합",vMerge:"세로 병합",trHeight:"행 높이"
};
function summary(e:Element,styles:Map<string,string>) {
  return Array.from(e.children).map(c=>{
    const key=name(c),v=attr(c,"val"),label=labels[key]??key;
    if (key==="sz"&&v) return label+" "+Number(v)/2+"pt";
    if (key==="pStyle"&&v) return label+" "+(styles.get(v)??v);
    if (["i","b","strike"].includes(key)) return label+(["off","0","false"].includes(v)?" 해제":"");
    const detail=v||attr(c,"w")||attr(c,"fill")||attr(c,"ascii");
    return label+(detail?" "+detail:"");
  }).join(", ")||"기본 서식";
}
const first=(p:Element,key:string)=>child(p,key)??p.insertBefore(p.ownerDocument.createElementNS(W,"w:"+key),p.firstChild);
function context(n:Element) {
  const pr=n.parentElement!,parent=pr.parentElement;
  const kind=name(pr);
  if (props.includes(name(n))) return "format";
  if (name(n)==="cellMerge"&&kind==="tcPr") return "merge";
  if (name(n)!=="ins"&&name(n)!=="del") return "other";
  if (kind==="trPr"&&name(parent)==="tr") return "row";
  if (kind==="rPr"&&name(parent)==="pPr") return "break";
  return kind==="p"?"inline":"other";
}
function inspect(n:Element,styles:Map<string,string>) {
  const pr=n.parentElement!,target=pr.parentElement!,inserted=name(n)==="ins";
  switch (context(n)) {
    case "row": {
      const row=children(target,"tc").map(c=>text(c)||"빈 셀").join(" │ ");
      return inserted?["표 행 삽입","",row]:["표 행 삭제",row,""];
    }
    case "break": {
      const p=target.parentElement!,left=text(p),right=p.nextElementSibling?text(p.nextElementSibling):"";
      return inserted?["문단 나누기",left+right,left+"¶ "+right]:["문단 병합",left+"¶ "+right,left+right];
    }
    case "merge": {
      const state=(v:string)=>v==="cont"?"위 셀과 병합":v==="rest"?"병합 시작":v||"단독 셀";
      return ["셀 세로 병합",state(attr(n,"vMergeOrig")),state(attr(n,"vMerge"))];
    }
    case "format": {
      const previous=child(n,name(pr));
      const current=pr.cloneNode(true) as Element;
      child(current,name(n))?.remove();
      const title=({pPr:"문단",rPr:"문자",tblPr:"표",trPr:"행",tcPr:"셀"} as Record<string,string>)[name(pr)]??"";
      return [title+" 서식 변경",previous?summary(previous,styles):"기본 서식",summary(current,styles)];
    }
    case "inline": return inserted?["텍스트 삽입","",text(n)]:["텍스트 삭제",oldText(n),""];
    default:return ["기타 변경",oldText(n),text(n)];
  }
}
function mergePair(n:Element) {
  const cell=n.parentElement!.parentElement!,row=cell.parentElement!;
  const col=children(row,"tc").indexOf(cell);
  const start=attr(n,"vMerge")==="rest";
  const other=start?row.nextElementSibling:row.previousElementSibling;
  if (name(other)!=="tr"||attr(n,"vMergeOrig")) return [n];
  const mate=child(child(children(other!,"tc")[col],"tcPr"),"cellMerge");
  if (!mate||attr(mate,"vMergeOrig")||attr(mate,"vMerge")!==(start?"cont":"rest")||
    ["author","date"].some(k=>attr(n,k)!==attr(mate,k))||Number(attr(mate,"id"))-Number(attr(n,"id"))!==(start?1:-1)) return [n];
  return [n,mate];
}
function resolve(n:Element,accept:boolean) {
  const pr=n.parentElement!,target=pr.parentElement!,keep=(name(n)==="ins")===accept;
  for (let e:Element|null=pr;e;e=e.parentElement)
    if (name(e)==="sdt"||tags.has(name(e))) throw Error(unsafe);
  if (changes(n).length) throw Error(unsafe);
  switch (context(n)) {
    case "inline":
      if (complex(n)||Array.from(n.children).some(r=>name(r)!=="r")||all(n,"delInstrText").length) throw Error(unsafe);
      if (keep) {
        for (const del of all(n,"delText")) {
          const t=del.ownerDocument.createElementNS(W,"w:t");
          t.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
          t.textContent=del.textContent;
          del.replaceWith(t);
        }
        n.replaceWith(...Array.from(n.childNodes));
      } else n.remove();
      return;
    case "row":
      if (keep) {n.remove();return;}
      if (complex(target)||changes(target).length!==1||children(target.parentElement!,"tr").length<=1||
        all(target.parentElement!,"vMerge").length) throw Error("마지막 행, 세로 병합 또는 다른 변경이 포함된 행은 삭제할 수 없습니다.");
      target.remove();
      return;
    case "break": {
      const p=target.parentElement!,next=p.nextElementSibling;
      if (keep) {n.remove();return;}
      if (!next||name(next)!=="p"||complex(p)||complex(next)||changes(p).length!==1||changes(next).length) throw Error(unsafe);
      // The surviving paragraph mark carries the properties of the second paragraph.
      const anchor=Array.from(next.children).find(e=>name(e)!=="pPr")??null;
      for (const e of Array.from(p.children)) if (name(e)!=="pPr") next.insertBefore(e,anchor);
      p.remove();
      return;
    }
    case "merge": {
      const pair=mergePair(n);
      if (pair.some(e=>changes(e.parentElement!).length!==1)) throw Error(unsafe);
      if (pair.length===1&&!!attr(n,"vMergeOrig")!==!!attr(n,"vMerge")&&!accept)
        throw Error("함께 복원할 병합 셀을 확인할 수 없습니다.");
      for (const entry of pair) {
        const parent=entry.parentElement!;
        const value=mergeState(attr(entry,accept?"vMerge":"vMergeOrig"));
        if (value) set(ensure(parent,"vMerge"),"val",value);
        else child(parent,"vMerge")?.remove();
        entry.remove();
      }
      return;
    }
    case "format": {
      if (name(n)!==name(pr)+"Change") throw Error(unsafe);
      if (accept) {n.remove();return;}
      const old=child(n,name(pr));
      if (!old||changes(pr).length!==1||complex(pr)) throw Error(unsafe);
      const restored=old.cloneNode(true) as Element;
      const mark=child(pr,"rPr");
      if (name(pr)==="pPr"&&mark&&!child(restored,"rPr")) restored.appendChild(mark.cloneNode(true));
      pr.replaceWith(restored);
      return;
    }
    default:throw Error("이 변경은 탐색만 지원합니다.");
  }
}

function plainParagraph(p:Element) {
  if (!p||name(p)!=="p"||complex(p)||changes(p).length||Array.from(p.children).some(e=>!["pPr","r"].includes(name(e)))||
    children(p,"r").some(r=>Array.from(r.children).some(t=>!["rPr","t"].includes(name(t))))) throw Error(unsafe);
}
function split(p:Element,offset:number) {
  let left=splitOffset(text(p),offset);
  const next=cloneWithoutIds(p,false),pr=child(p,"pPr");
  if (pr) next.appendChild(cloneWithoutIds(pr));
  p.after(next);
  for (const r of children(p,"r")) {
    if (!left) {next.appendChild(r);continue;}
    const size=text(r).length;
    if (size<=left) {left-=size;continue;}
    const copy=cloneWithoutIds(r);
    const dest=children(copy,"t");
    children(r,"t").forEach((t,i)=>{
      const value=t.textContent??"",at=Math.min(left,value.length);
      t.textContent=value.slice(0,at);
      dest[i].textContent=value.slice(at);
      left-=at;
      for (const node of [t,dest[i]]) node.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");
    });
    next.appendChild(copy);
  }
}
function record(body:Element,d:Request,styles:Map<string,string>) {
  const author=authorName(d.author),date=new Date().toISOString();
  const next=newIds(all(body,"*").map(e=>attr(e,"id")).filter(Boolean),d.action==="merge");
  function mark(parent:Element,key:string) {
    const node=add(parent,key);
    set(node,"id",next());set(node,"author",author);set(node,"date",date);
    return node;
  }
  if (d.action==="style"||d.action==="split"||d.action==="join") {
    const p=children(body,"p")[d.at];
    plainParagraph(p);
    const pr=first(p,"pPr");
    if (d.action==="style") {
      if (!styles.has(d.style)||val(pr,"pStyle")===d.style) throw Error("기존과 다른 문단 스타일을 선택하세요.");
      const old=pr.cloneNode(true) as Element;
      child(old,"rPr")?.remove();
      set(first(pr,"pStyle"),"val",d.style);
      mark(pr,"pPrChange").appendChild(old);
      return;
    }
    if (d.action==="split") split(p,d.offset);
    else {
      if (name(p.nextElementSibling)!=="p") throw Error("바로 뒤에 일반 문단이 있어야 합니다.");
      plainParagraph(p.nextElementSibling!);
    }
    const run=child(pr,"rPr")??add(pr,"rPr");
    mark(run,d.action==="split"?"ins":"del");
    return;
  }
  const row=children(body,"tbl").flatMap(t=>children(t,"tr"))[d.at];
  if (!row||complex(row)||changes(row).length||all(row,"tbl").length||all(row.parentElement!,"vMerge").length||
    all(row,"gridSpan").length||all(row,"hMerge").length) throw Error("다른 변경이나 병합이 없는 일반 행을 선택하세요.");
  if (d.action==="merge") {
    const below=row.nextElementSibling;
    if (!below||name(below)!=="tr"||complex(below)||changes(below).length||all(below,"gridSpan").length||
      all(below,"hMerge").length||all(below,"tbl").length||[row,below].some(r=>all(r,"gridBefore").length||all(r,"gridAfter").length))
      throw Error("같은 격자의 아래 행이 필요합니다.");
    const cells=[row,below].map(r=>children(r,"tc")[d.column]);
    if (cells.some(c=>!c)||text(cells[1])||all(cells[1],"tab").length||all(cells[1],"br").length)
      throw Error("바로 아래 셀이 비어 있는 열을 선택하세요.");
    cells.forEach((c,i)=>{
      const pr=ensure(c,"tcPr");
      set(ensure(pr,"vMerge"),"val",i?"continue":"restart");
      set(mark(pr,"cellMerge"),"vMerge",i?"cont":"rest");
    });
  } else if (d.action==="rowIn") {
    const copy=cloneWithoutIds(row);
    for (const c of children(copy,"tc")) {
      for (const e of Array.from(c.children)) if (name(e)!=="tcPr") e.remove();
      add(c,"p");
    }
    mark(ensure(copy,"trPr"),"ins");
    row.after(copy);
  } else {
    if (children(row.parentElement!,"tr").length<2) throw Error("표의 마지막 행은 삭제할 수 없습니다.");
    mark(ensure(row,"trPr"),"del");
  }
}

export function revisionSource(bytes:Uint8Array,canvas:HTMLElement,canEdit:boolean,coreXml?:string) {
  const zip=readZipEntries(bytes),doc=parse(zip.readEntryBytes(part)!,"document"),body=child(doc.documentElement,"body")!;
  const settings=zip.readEntryBytes("word/settings.xml"),styleBytes=zip.readEntryBytes("word/styles.xml");
  const protectedDoc=!!(settings&&child(parse(settings,"settings").documentElement,"documentProtection"))||!!all(body,"permStart").length;
  const styles=new Map<string,string>();
  if (styleBytes) for (const s of children(parse(styleBytes,"styles").documentElement,"style")) {
    if (attr(s,"type")==="paragraph") styles.set(attr(s,"styleId"),val(s,"name")||attr(s,"styleId"));
  }
  const paras=children(body,"p"),rows=children(body,"tbl").flatMap(t=>children(t,"tr"));
  const ord=new Map(paras.map((p,i)=>[p,i]));
  const positions=new Map<Element,string>();
  paras.forEach((p,i)=>positions.set(p,"문단 "+(i+1)));
  children(body,"tbl").forEach((t,i)=>{
    positions.set(t,"표 "+(i+1));
    children(t,"tr").forEach((r,j)=>positions.set(r,"표 "+(i+1)+" · "+(j+1)+"행"));
  });
  const pageFor=paragraphPages(canvas);
  const list=changes(body).map((n):Change=>{
    const [label,before,after]=inspect(n,styles);
    let block:Element|null=n;
    while (block&&!positions.has(block)) block=block.parentElement;
    const page=block&&name(block)==="p"&&text(block)?Number(pageFor(ord.get(block)!,text(block))):0;
    return {author:attr(n,"author"),date:attr(n,"date"),id:attr(n,"id"),location:block?positions.get(block)!:"본문",
      page:page||0,label,before,after};
  });
  function write(change:(target:Element)=>void) {
    if (!canEdit||protectedDoc) throw Error("읽기 전용 문서입니다.");
    const copy=doc.cloneNode(true) as XMLDocument;
    change(child(copy.documentElement,"body")!);
    const files:Record<string,Uint8Array>=Object.create(null),encode=new TextEncoder();
    for (const k of zip.entries.keys()) files[k]=k===part?
      encode.encode(new XMLSerializer().serializeToString(copy)):zip.readEntryBytes(k)!;
    if (coreXml&&files["docProps/core.xml"]) files["docProps/core.xml"]=encode.encode(coreXml);
    return zipSync(files,{level:6});
  }
  return {list,styles,editable:canEdit&&!protectedDoc,
    paragraphs:paras.map(p=>positions.get(p)+" · "+text(p).slice(0,35)),
    rows:rows.map(r=>({label:positions.get(r)+" · "+text(r).slice(0,32),count:children(r,"tc").length})),
    decide:(index:number,accept:boolean)=>write(target=>resolve(changes(target)[index],accept)),
    record:(d:Request)=>write(target=>record(target,d,styles))};
}
export type RevisionSource=ReturnType<typeof revisionSource>;
