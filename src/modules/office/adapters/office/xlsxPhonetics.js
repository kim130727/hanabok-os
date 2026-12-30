import {SaxesParser} from "saxes";
import {readZipEntries,resolveRelTarget} from "./ooxmlPackage.js";

function visit(xml,open,text,close) {
  const parser=new SaxesParser();
  parser.on("opentag",tag=>open(tag.name.split(":").pop(),tag.attributes));
  if (text) {parser.on("text",text);parser.on("cdata",text);}
  if (close) parser.on("closetag",tag=>close(tag.name.split(":").pop()));
  parser.write(xml).close();
}

// The engine concatenates all <t> nodes, including the runs under rPh.
// Keep only annotated cells. Unannotated sheets use the ordinary PHONETIC formula.
export function phoneticCells(bytes,sheetName) {
  const zip=readZipEntries(bytes);
  const decode=path=>new TextDecoder().decode(zip.readEntryBytes(path)??undefined);
  const cells=new Map(),shared=new Map();
  let id,path;
  visit(decode("xl/workbook.xml"),(name,a)=>{
    if (name==="sheet"&&a.name===sheetName) id=a["r:id"];
  });
  if (!id) return cells;
  const rels="xl/_rels/workbook.xml.rels";
  visit(decode(rels),(name,a)=>{
    if (name==="Relationship"&&a.Id===id&&a.TargetMode!=="External")
      path=resolveRelTarget(rels,a.Target);
  });
  if (!path) return cells;
  function scan(xml,isShared) {
    let index=-1,address,type,value,base,runs,current,field;
    visit(xml,(name,a)=>{
      if (name===(isShared?"si":"c")) {
        index++;address=a.r;type=a.t;value="";base="";runs=[];current=null;
      } else if (name==="rPh"&&runs) {
        current={start:Number(a.sb),end:Number(a.eb),text:""};
        runs.push(current);
      } else if (name==="t"||name==="v") field=name;
    },s=>{
      if (field==="v") value+=s;
      if (field==="t") {
        if (current) current.text+=s;
        else base+=s;
      }
    },name=>{
      if (name==="t"||name==="v") field=null;
      if (name==="rPh") current=null;
      if (name!==(isShared?"si":"c")) return;
      if (!isShared&&type==="s"&&value&&shared.has(Number(value))) cells.set(address,shared.get(Number(value)));
      if (!runs.length) return;
      let at=0,reading="",joined=base;
      for (const {start,end,text} of runs) {
        if (!(at<=start&&start<end&&end<=base.length)) return;
        reading+=base.slice(at,start)+text;
        at=end;
        joined+=text;
      }
      const entry={joined,reading:reading+base.slice(at)};
      if (isShared) shared.set(index,entry);
      else if (address) cells.set(address,entry);
    });
  }
  const strings=decode("xl/sharedStrings.xml");
  if (strings.includes("rPh")) scan(strings,true);
  const sheet=decode(path);
  if (shared.size||sheet.includes("rPh")) scan(sheet,false);
  return cells;
}
