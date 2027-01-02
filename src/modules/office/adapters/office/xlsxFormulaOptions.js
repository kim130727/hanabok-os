import {syntaxCommit,prepareIntersection,originalIntersection} from "./xlsxFormulaSyntax.js";

// The 0.6.1 engine ignores XLOOKUP search_mode, rejects XMATCH match_mode 2
// and treats a multi-area INDEX as a scalar. Keep the entered expression
// in the unused branch so it can be written back without a side table.
function argumentsOf(text) {
  const parts=[];
  let depth=0,quoted=false,begin=0;
  for (let i=0;i<text.length;i++) {
    const ch=text[i];
    if (ch==='"') {
      if (quoted&&text[i+1]==='"') i++;
      else quoted=!quoted;
    } else if (!quoted) {
      if (ch==="(") depth++;
      if (ch===")"&&--depth<0) return [];
      if (ch===","&&!depth) {parts.push(text.slice(begin,i).trim());begin=i+1;}
    }
  }
  if (quoted||depth) return [];
  return [...parts,text.slice(begin).trim()];
}

const cell=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i;
const scalar=token=>cell.test(token)||/^(?:"(?:[^"]|"")*"|[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?%?|TRUE|FALSE)$/i.test(token);
function range(ref) {
  const ends=ref.split(":");
  if (ends.length>2) return;
  const point=token=>{
    const m=cell.exec(token);
    if (!m) return;
    const col=[...m[1].toUpperCase()].reduce((n,ch)=>26*n+ch.charCodeAt(0)-64,0);
    if (col<=16384&&+m[2]<=1048576) return {col,row:+m[2]};
  };
  const a=point(ends[0]),b=point(ends.at(-1));
  if (a&&b&&b.row>=a.row&&b.col>=a.col) return {height:b.row-a.row+1,width:b.col-a.col+1};
}

function wildcard(key,lookup,order) {
  // COUNTIF supports Excel's *, ? and ~ escapes. Ignore nontext cells
  // even when their displayed values would match the text pattern.
  // Excel strips an unpaired escape, including one at the end of a pattern.
  // Keep escaped wildcard pairs intact for COUNTIF.
  const pattern=key.startsWith('"')?key.replace(/~[~?*]|~/g,s=>s.length===1?"":s):key;
  if (pattern==='""'&&key!==pattern) return "NA()";
  const hits='MAP('+lookup+',LAMBDA(_hbitem,IF(ISTEXT(_hbitem),COUNTIF(_hbitem,"="&'+pattern+'),0)))';
  const result='IF(ISTEXT('+key+'),XMATCH(1,'+hits+',0,'+order+'),XMATCH('+key+','+lookup+',0,'+order+'))';
  return cell.test(key)?'IF('+key+'="~",NA(),'+result+')':result;
}

function fallback(name,args) {
  if (name==="INDEX") {
    const [areas,r,c,area="1"]=args;
    if (args.length<3||args.length>4||!areas.startsWith("(")||!areas.endsWith(")")||
        !(cell.test(area)||/^[1-9]\d*$/.test(area))||![r,c].every(v=>cell.test(v)||/^[1-9]\d*$/.test(v))) return;
    const refs=argumentsOf(areas.slice(1,-1));
    if (refs.length<2||!refs.every(range)) return;
    if (cell.test(area)) {
      const choices=refs.map(ref=>"INDEX("+ref+","+r+","+c+")");
      return "IF(OR("+area+"<1,"+area+">"+refs.length+"),#REF!,CHOOSE("+area+","+choices.join(",")+"))";
    }
    return +area>refs.length?"#REF!":"INDEX("+refs[+area-1]+","+r+","+c+")";
  }
  const [key,lookup]=args;
  if (!lookup||!scalar(key)) return;
  const input=range(lookup);
  if (!input||Math.min(input.width,input.height)!==1) return;
  if (name==="MATCH") {
    if (args.length!==3||args[2]!=="-1") return;
    // In descending order Excel selects the first exact duplicate but
    // the last eligible item for an in-between key.
    return "LET(_hbpos,XMATCH("+key+","+lookup+",0),IF(ISNA(_hbpos),MATCH("+key+","+lookup+",-1),_hbpos))";
  }
  if (name==="XMATCH") {
    const [,,mode,order="1"]=args;
    if (args.length>4||mode!=="2"||!["1","-1"].includes(order)||Math.max(input.width,input.height)>4096) return;
    return wildcard(key,lookup,order);
  }
  const [,,result,missing,mode,search]=args;
  if (args.length!==6||search!=="-1"||!["","0","1","-1","2"].includes(mode)||missing&&!scalar(missing)) return;
  const output=range(result);
  if (!output||output.height!==input.height||output.width!==input.width) return;
  if (mode==="2"&&Math.max(input.width,input.height)>4096) return;
  const pos=mode==="2"?wildcard(key,lookup,"-1"):"XMATCH("+key+","+lookup+","+(mode||"0")+",-1)";
  const value="INDEX("+result+","+(input.width===1?"_hbpos,1":"1,_hbpos")+")";
  // Handle an absent key independently of a matched result that itself holds #N/A.
  return "LET(_hbpos,"+pos+","+(missing?"IF(ISNA(_hbpos),"+missing+","+value+")":value)+")";
}

// Preserve strings verbatim, including text that looks like an OOXML prefix.
function prefixes(text) {
  return text.replace(/"(?:[^"]|"")*"|(?:_xlfn\.)?(?:LET|XMATCH|LAMBDA|MAP)\(|(?:_xlpm\.)?_hb(?:item|pos)\b/gi,token=>{
    if (token.startsWith('"')) return token;
    const bare=token.replace(/^_(?:xlfn|xlpm)\./i,"");
    return (bare.endsWith("(")?"_xlfn.":"_xlpm.")+bare;
  });
}

// The pinned engine uses 0^0 = 1 and reports #NUM! for 0 raised to a
// negative exponent. Excel evaluates both operands before choosing the error.
// Only duplicate scalar references and constants, never volatile expressions.
const operand=String.raw`(?:\$?[A-Z]{1,3}\$?[1-9]\d{0,6}|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?|TRUE|FALSE|"[^"]*")`;
const binary=new RegExp("^("+operand+")\\s*([+*/^-])\\s*("+operand+")$","i");
const power=new RegExp("^POWER\\(\\s*("+operand+")\\s*,\\s*("+operand+")\\s*\\)$","i");
function ungroup(value) {
  // Accept only complete thousands groups in arithmetic text literals.
  if (!/^"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?"$/.test(value)) return value;
  return value.replaceAll(",","");
}

function scalarAlternative(expression) {
  const pair=binary.exec(expression);
  const args=pair??power.exec(expression);
  if (!args) return;
  const op=pair?pair[2]:"^";
  const left=ungroup(args[1]),right=ungroup(args.at(-1));
  const plain=left+op+right;
  const converted=left!==args[1] || right!==args.at(-1);
  if (op!=="^" || (Number.isFinite(+left) && +left!==0) || +right>0)
    return converted?plain:undefined;
  // Multiplication coerces blanks and booleans, but keeps "" a #VALUE! error.
  return "IF(("+left+")*1=0,IF(("+right+")*1=0,#NUM!,IF(("+right+")*1<0,#DIV/0!,0)),"+plain+")";
}

// Keep corrections inside their original branch so IF and IFERROR remain lazy.
function arithmeticAlternative(expression) {
  if (!/\^|POWER\(|\d,\d{3}/i.test(expression)) return;
  const conditional=/^(IF|IFERROR)\(([\s\S]*)\)$/i.exec(expression);
  if (!conditional) return scalarAlternative(expression);
  if (/['{}\[\]]/.test(expression)) return;
  const args=argumentsOf(conditional[2]);
  if (args.length<2 || args.length>(conditional[1].toUpperCase()==="IF"?3:2)) return;
  const changed=args.map(arg=>scalarAlternative(arg)??arg);
  if (changed.some((value,i)=>value!==args[i])) return conditional[1]+"("+changed.join(",")+")";
}

const marker='IF(N("hanabok.xlsx.options"),';
export function optionFormula(formula,xml=false) {
  if (formula.length>8191 || formula.startsWith(marker)) return formula;
  const match=/^(?:_xlfn\.)?(INDEX|MATCH|XMATCH|XLOOKUP)\(([\s\S]*)\)$/i.exec(formula);
  const alt=match?fallback(match[1].toUpperCase(),argumentsOf(match[2])):arithmeticAlternative(formula);
  if (!alt) return formula;
  const wrapped=marker+formula+","+(xml&&match?prefixes(alt):alt)+")";
  return wrapped.length<=8191?wrapped:formula;
}

export function originalOption(formula) {
  if (!formula.startsWith(marker)||!formula.endsWith(")")) return formula;
  const parts=argumentsOf(formula.slice(3,-1));
  if (parts.length!==3) return formula;
  const original=parts[1];
  // Never unwrap an edited branch or an arbitrary IF from the source workbook.
  return optionFormula(original,true)===formula?original:formula;
}

export function formulaCommit(input) {
  const syntax=syntaxCommit(input);
  return syntax.action==="accept"?optionCommit(input):syntax;
}

export function optionCommit(input) {
  if (!input.startsWith("=")) return {action:"accept"};
  const adjusted="="+optionFormula(input.slice(1));
  return adjusted===input?{action:"accept"}:{action:"replace",input:adjusted};
}

// Excel uses XLDAPR cell metadata to distinguish a dynamic array from
// implicit intersection. Never assume index 1 in a foreign metadata table.
const metadataPath="xl/metadata.xml";
const relsPath="xl/_rels/workbook.xml.rels";
const manifestPath="[Content_Types].xml";
const metadata='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'+
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'+
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'+
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

export function arrayMetadata(zip,changed) {
  const read=path=>new TextDecoder().decode(zip.readEntryBytes(path)??undefined);
  const rels=read(relsPath),manifest=read(manifestPath);
  if (zip.entries.has(metadataPath)) {
    const table=read(metadataPath);
    return /<metadataTypes count="1">\s*<metadataType name="XLDAPR"/.test(table)&&
      /<cellMetadata count="1">\s*<bk>\s*<rc t="1" v="0"/.test(table)&&
      /dynamicArrayProperties fDynamic="1"/.test(table)&&rels.includes("/sheetMetadata");
  }
  if (!rels.includes("</Relationships>")||!manifest.includes("</Types>")||
      rels.includes("/sheetMetadata")||manifest.includes("/xl/metadata.xml")) return false;
  let id="rIdHBArray";
  while (rels.includes('"'+id+'"')||rels.includes("'"+id+"'")) id+="A";
  const rel='<Relationship Id="'+id+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>';
  const type='<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>';
  const encoder=new TextEncoder();
  changed.set(metadataPath,encoder.encode(metadata));
  changed.set(relsPath,encoder.encode(rels.replace("</Relationships>",rel+"</Relationships>")));
  changed.set(manifestPath,encoder.encode(manifest.replace("</Types>",type+"</Types>")));
  return true;
}

const entities={amp:"&",lt:"<",gt:">",quot:'"',apos:"'"};
const decode=s=>s.replace(/&(amp|lt|gt|quot|apos);/g,(_,key)=>entities[key]);
const encode=s=>s.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;").replaceAll("'","&apos;");

export function worksheetOptions(xml,editing,canSpill) {
  if (!/(?:XLOOKUP|MATCH|INDEX|UNIQUE|FILTER|SORTBY)\(/i.test(xml) &&
      !(editing?/<f>[^<]*(?: |\^|POWER\(|\d,\d{3})/i.test(xml):xml.includes("hanabok.xlsx."))) return xml;
  // Limit changes to complete worksheet cells. Do not rewrite shared formulas,
  // names, literals, XML comments or other metadata.
  return xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<c\b([^>]*)>(\s*)<f\b([^>]*)>([^<]+)<\/f>/g,
    (all,attrs,gap,fattrs,text)=>{
      if (!attrs||attrs.endsWith("/")||fattrs.includes('t="shared"')) return all;
      if (!editing&&/^(?:_xlfn\.)?(?:_xlws\.)?(?:UNIQUE|SORTBY|FILTER)\(/i.test(text)) {
        const address=/\sr="([A-Z]{1,3}\d+)"/.exec(attrs)?.[1];
        if (!address||/\scm=/.test(attrs)||fattrs&&!/^\s+t="array" ref="[A-Z0-9:]+"$/.test(fattrs)||!canSpill(!!fattrs)) return all;
        // Preserve a saved spill extent. New anchors must not claim any
        // neighbours: Excel and WASM check for occupied cells when reopening.
        const array=fattrs||' t="array" ref="'+address+'"';
        return '<c'+attrs+' cm="1">'+gap+'<f'+array+'>'+text+'</f>';
      }
      if (fattrs||/&#/.test(text)) return all;
      const input=decode(text);
      const output=editing?optionFormula(prepareIntersection(input),true):originalIntersection(originalOption(input));
      return output===input?all:"<c"+attrs+">"+gap+"<f>"+encode(output)+"</f>";
    });
}
