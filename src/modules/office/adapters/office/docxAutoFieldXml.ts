import type {Properties} from "./documentProperties";
import {fieldDocument,scan} from "./docxFieldXml";
import {parse} from "./docxSettingsXml";
import {attr,child,children,text,val} from "./docxTableXml";
import {safeLink} from "./inputSafety.js";
import {emailTarget} from "./docxReferences";
import {computeDocxStatsFromXml} from "./docxStats";
import {tableDataSource,type TableDataSource} from "./docxTableDataXml";
import {expression,position} from "./docxTableData";
import {parseAuto,literal,quoted,headingText,type Code} from "./docxAutoFields";

export type Draft={at:number;existing:number;code:Code;table:number;target:string;formula:string};
function headings(paras:Element[],styles?:Uint8Array) {
  const names=new Map<string,string>();
  if (styles) for (const style of children(parse(styles,"styles").documentElement,"style")) {
    if (attr(style,"type")!=="paragraph") continue;
    const name=val(style,"name");
    if (name&&(/^[0-8]$/.test(val(child(style,"pPr"),"outlineLvl"))||/^(?:heading|제목)\s*[1-9]$/i.test(name)))
      names.set(attr(style,"styleId"),name);
  }
  return paras.flatMap((p,at)=>{
    const id=val(child(p,"pPr"),"pStyle");
    const name=names.get(id)??id.replace(/^Heading([1-9])$/i,"Heading $1");
    if (!names.has(id)&&!/^Heading[1-9]$/i.test(id)) return [];
    return [{at,name,value:text(p).trim()}];
  });
}

export function autoFieldSource(bytes:Uint8Array,model:Properties,selection:Parameters<typeof tableDataSource>[1]) {
  const properties=model.extras.filter(p=>/^(lpwstr|lpstr|bstr|i4|int|r8|bool)$/.test(p.type));
  function parseField(raw:string) {
    const code=parseAuto(raw);
    if (code?.kind==="DOCPROPERTY"&&!properties.some(p=>p.name===code.input)) return;
    return code;
  }
  const {paras,body,found,blocked,write,copy,zip}=fieldDocument(bytes,model,parseField);
  const paragraphs=paras.map((p,i)=>(i+1)+". "+(text(p).trim().slice(0,42)||"본문 문단"));
  const selected=paras.findIndex(p=>selection?.paraId&&p.getAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml","paraId")===selection.paraId);
  const rows=headings(paras,zip.readEntryBytes("word/styles.xml")??undefined);
  const tables=children(body,"tbl").map((t,i)=>(i+1)+"번 표 · "+children(t,"tr").length+"행");
  let data:TableDataSource|undefined;
  function formula(d:Draft) {
    if (!tables[d.table]) throw Error("계산할 본문 표를 선택하세요.");
    data??=tableDataSource(bytes,selection);
    const {op,range}=expression(d.formula);
    const target=d.target.trim().toUpperCase();
    position(target,data.matrices[d.table]);
    const plan=data.plan(d.table,{op:op as "SUM"|"AVERAGE",range,target,source:"",keys:[],start:0,end:0});
    return {instruction:"="+op+"("+range+")",value:plan.lines.join("\n"),apply:plan.apply};
  }

  const counts=new Map<number,ReturnType<typeof computeDocxStatsFromXml>>();
  function statistics(existing:number) {
    if (!counts.has(existing)) {
      // Do not count this field's own cached digits on a refresh.
      const root=existing<0?body:body.cloneNode(true) as Element;
      if (existing>=0) {
        const item=scan(children(root,"p"),parseField).found[existing];
        item.results.forEach(e=>{e.textContent="";});
      }
      counts.set(existing,computeDocxStatsFromXml(new XMLSerializer().serializeToString(root)));
    }
    return counts.get(existing)!;
  }
  function preview(d:Draft):{instruction:string;value:string;apply?:(tbl:Element)=>void} {
    const current=found[d.existing];
    if (d.existing!==-1&&!current) throw Error("갱신할 필드를 선택하세요.");
    const code=current?.code??d.code,at=current?.at??d.at;
    const {kind,input}=code;
    if (kind==="FORMULA") return formula(d);
    if (!paras[at]||blocked.has(at)) throw Error("변경 기록이나 복잡한 필드가 없는 본문 문단을 선택하세요.");
    if (kind==="DOCPROPERTY") {
      const matches=properties.filter(p=>p.name.toLowerCase()===input.toLowerCase());
      if (matches.length!==1||!matches[0].value) throw Error("값이 있고 이름이 고유한 사용자 속성을 선택하세요.");
      return {instruction:kind+" "+quoted(input),value:matches[0].value};
    }
    if (kind==="STYLEREF") {
      const value=headingText(rows,at,input);
      return {instruction:kind+" "+quoted(input),value};
    }
    if (kind==="NUMWORDS"||kind==="NUMCHARS") {
      const stats=statistics(d.existing);
      return {instruction:kind,value:String(kind==="NUMWORDS"?stats.words:stats.charsWithoutSpaces)};
    }
    if (kind==="HYPERLINK") {
      if (current&&current.previous!==input)
        throw Error("링크 주소와 표시 문구가 다른 기존 필드는 유지합니다.");
      if (!safeLink(input)||input.startsWith("#")||/%(?:0a|0d)/i.test(input))
        throw Error("웹 주소 또는 mailto 이메일 주소만 허용합니다.");
      if (/^mailto:/i.test(input)) emailTarget(input.slice(7));
      return {instruction:kind+" "+quoted(input),value:input};
    }
    return literal(code);
  }
  function save(d:Draft) {
    const result=preview(d);
    const apply=result.apply;
    if (apply) return copy(target=>apply(children(target,"tbl")[d.table]));
    return write(d.at,d.existing,result.instruction,result.value);
  }
  return {paragraphs,selected:Math.max(0,selected),tables,styles:[...new Set(rows.map(r=>r.name))],
    properties:properties.map(p=>p.name),existing:found.map(({at,code,instruction,previous})=>({at,code,instruction,previous})),
    preview,save};
}
export type AutoFieldSource=ReturnType<typeof autoFieldSource>;
