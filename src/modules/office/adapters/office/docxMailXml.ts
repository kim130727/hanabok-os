import type {Properties} from "./documentProperties";
import {add,fieldDocument} from "./docxFieldXml";
import {parse} from "./docxSettingsXml";
import {W,attr,child,children} from "./docxTableXml";
import {marker,rule,type Rule} from "./docxMailMerge";

const unsupported="잠긴 필드, 변경 기록이나 복합 병합 필드가 있습니다. 일반 본문 또는 표 셀에서 병합하세요.";
const all=(e:Element,name:string)=>Array.from(e.getElementsByTagNameNS(W,name));
const locked=(e:Element)=>["1","true","on"].includes(attr(e,"fldLock"));
type Slot={rule:Rule;replace:(value:string)=>void};
const is=(e:Element,k:string)=>e.namespaceURI===W&&e.localName===k;

function writeText(t:Element,value:string) {
  const pieces=value.split(/(\r\n|[\n\r\t])/);
  const space="http://www.w3.org/XML/1998/namespace";
  t.setAttributeNS(space,"xml:space","preserve");
  t.textContent=pieces[0];
  let last=t;
  for (let i=1;i<pieces.length;i+=2) {
    const br=t.ownerDocument.createElementNS(W,pieces[i]==="\t"?"w:tab":"w:br");
    const next=t.cloneNode(false) as Element;
    next.textContent=pieces[i+1];
    last.after(br,next);
    last=next;
  }
}

// Keep surrounding runs intact when the editor splits a typed marker across runs.
function markers(nodes:Element[],slots:Slot[]) {
  const text=nodes.map(n=>n.textContent).join("");
  let start=0,offset=0;
  for (const match of text.matchAll(/\{\{([^{}]+)\}\}/gu)) {
    const at=match.index!,end=at+match[0].length;
    while (offset+nodes[start].textContent!.length<=at) offset+=nodes[start++].textContent!.length;
    const first=start,left=at-offset;
    while (offset+nodes[start].textContent!.length<end) offset+=nodes[start++].textContent!.length;
    const last=start,right=end-offset;
    slots.push({rule:marker(match[1]),replace(value) {
      const prefix=nodes[first].textContent!.slice(0,left);
      const suffix=nodes[last].textContent!.slice(right);
      if (last!==first) {
        for (let i=first+1;i<last;i++) nodes[i].textContent="";
        writeText(nodes[last],suffix);
      }
      writeText(nodes[first],prefix+value+(last===first?suffix:""));
    }});
  }
}

function complex(nodes:Element[],begin:number,level=0):{code:string;end:number;style?:Element;unsafe:boolean} {
  let code="",result=false,style:Element|undefined,unsafe=false;
  if (level>4) throw Error(unsupported);
  for (let i=begin+1;i<nodes.length;i++) {
    const run=nodes[i],type=attr(child(run,"fldChar"),"fldCharType");
    if (type==="begin") {
      const nested=complex(nodes,i,level+1);
      const inner=rule(nested.code);
      if (!result&&inner?.kind==="value"&&!nested.unsafe&&!inner.picture) {
        const quoted=code.endsWith('"');
        code+=quoted?inner.name:'"'+inner.name+'"';
      } else unsafe=true;
      i=nested.end;
    } else if (type==="end") return {code,end:i,style,unsafe};
    else if (type==="separate") result=true;
    else if (!result) code+=children(run,"instrText").map(t=>t.textContent).join("");
    else if (child(run,"t")) style??=child(run,"rPr");
  }
  throw Error("한 문단 안에서 끝나는 필드를 사용하세요.");
}

function slotsIn(body:Element) {
  const slots:Slot[]=[];
  const handled=new Set<Element>();
  for (const p of all(body,"p")) {
    const nodes=Array.from(p.children);
    const before=slots.length;
    let plain:Element[]=[];
    function flush() {if (plain.length) markers(plain,slots);plain=[];}
    for (let i=0;i<nodes.length;i++) {
      const e=nodes[i],simple=is(e,"fldSimple"),begin=child(e,"fldChar");
      if (is(e,"r")&&Array.from(e.children).every(c=>is(c,"rPr")||is(c,"t"))) {
        plain.push(...children(e,"t"));
        continue;
      }
      flush();
      if (!simple&&attr(begin,"fldCharType")!=="begin") continue;
      const field=simple?{code:attr(e,"instr"),end:i,style:child(child(e,"r"),"rPr"),unsafe:false}:complex(nodes,i);
      const parsed=rule(field.code),range=nodes.slice(i,field.end+1);
      i=field.end;
      if (!parsed) continue;
      for (const node of range) handled.add(node);
      const runs=simple?Array.from(e.children):range;
      if (field.unsafe||locked(e)||runs.some(r=>!is(r,"r")||Array.from(r.children).some(c=>
          c.namespaceURI!==W||!["rPr","t","instrText","fldChar"].includes(c.localName)||locked(c))||
          children(r,"fldChar").length>1||child(r,"fldChar")&&child(r,"t")||all(r,"rPrChange").length))
        throw Error(unsupported);
      slots.push({rule:parsed,replace(value) {
        const run=body.ownerDocument.createElementNS(W,"w:r");
        const style=field.style??child(e,"rPr");
        if (style) run.append(style.cloneNode(true));
        writeText(add(run,"t"),value);
        e.before(run);
        for (const n of range) n.remove();
      }});
    }
    flush();
    if (slots.length>before) {
      for (let a=p.parentElement;a&&a!==body;a=a.parentElement)
        if (a.namespaceURI!==W||!["tbl","tr","tc"].includes(a.localName)) throw Error(unsupported);
      if (["ins","del","moveFrom","moveTo","pPrChange","rPrChange"].some(k=>all(p,k).length)) throw Error(unsupported);
    }
  }
  // Do not leave another recipient's cached value in an unsupported nested field.
  for (const e of all(body,"fldSimple")) {
    if (!handled.has(e)&&/\b(?:MERGEFIELD|NEXT|NEXTIF|SKIPIF)\b/i.test(attr(e,"instr"))) throw Error(unsupported);
  }
  const remaining=all(body,"instrText").filter(t=>!handled.has(t.parentElement!));
  if (/\b(?:MERGEFIELD|NEXT|NEXTIF|SKIPIF)\b/i.test(remaining.map(t=>t.textContent).join(""))) throw Error(unsupported);
  if (slots.length&&slots.every(s=>s.rule.kind==="next")) throw Error("병합할 열을 지정하세요.");
  return slots;
}

function detach(files:Record<string,Uint8Array>) {
  const path="word/settings.xml",rels="word/_rels/settings.xml.rels";
  if (!files[path]) return;
  const doc=parse(files[path],"settings"),merge=child(doc.documentElement,"mailMerge");
  if (!merge) return;
  const encode=(d:Document)=>new TextEncoder().encode(new XMLSerializer().serializeToString(d));
  merge.remove();
  files[path]=encode(doc);
  if (files[rels]) {
    const links=parse(files[rels],"Relationships","http://schemas.openxmlformats.org/package/2006/relationships");
    for (const link of Array.from(links.documentElement.children))
      if (link.getAttribute("Type")?.endsWith("/mailMergeSource")) link.remove();
    files[rels]=encode(links);
  }
}

export function mailSource(bytes:Uint8Array,model:Properties) {
  const {body,copy}=fieldDocument(bytes,model,()=>undefined);
  const rules=slotsIn(body).map(slot=>slot.rule);
  const width=1+rules.filter(r=>r.kind==="next").length;
  if (rules.length>500||width>50) throw Error("병합 필드 수 또는 NEXT 개수를 줄여 주세요.");
  function save(values:string[]) {
    if (values.length!==rules.length||!rules.length) throw Error("병합 필드를 확인하세요.");
    return copy((target,files)=>{
      const slots=slotsIn(target);
      for (let i=slots.length-1;i>=0;i--) slots[i].replace(values[i]);
      detach(files);
    });
  }
  return {rules,width,save};
}
export type MailSource=ReturnType<typeof mailSource>;
