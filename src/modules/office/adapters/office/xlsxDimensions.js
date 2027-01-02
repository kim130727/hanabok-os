import {strToU8,zipSync} from "fflate";
import {walk,openSheet,assertWritable} from "./xlsxRangeParts.js";

// One-based inclusive indices in OOXML. Row height uses points, column
// width uses the workbook's character-width units, not CSS pixels.
export function lineBounds(axis,text) {
  const parts=text.trim().toUpperCase().split(":");
  const parse=s=>{
    if (axis==="row" && /^[1-9]\d{0,6}$/.test(s)) return Number(s);
    if (axis==="column" && /^[A-Z]{1,3}$/.test(s))
      return [...s].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0);
    return 0;
  };
  const a=parse(parts[0]),b=parse(parts.at(-1));
  if (!a || !b || parts.length>2 || Math.max(a,b)>(axis==="row"?1048576:16384))
    throw Error(axis==="row"?"행 번호는 1부터 1048576까지입니다.":"열 이름은 A부터 XFD까지입니다.");
  return [Math.min(a,b),Math.max(a,b)];
}

export function columnName(n) {
  let label="";
  for (;n>0;n=Math.floor((n-1)/26)) label=String.fromCharCode(65+(n-1)%26)+label;
  return label;
}

export function parseSize(axis,value) {
  const max=axis==="row"?409:255;
  if (!Number.isFinite(value) || value<1 || value>max)
    throw Error((axis==="row"?"높이":"너비")+"는 1~"+max+" 사이로 입력하세요.");
  return Math.round(value*100)/100;
}

export function attributes(tag,patch) {
  const pending={...patch};
  // Match whole quoted attributes so values containing equals signs or
  // attribute-like strings are never interpreted as markup.
  const changed=tag.replace(/\s+([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g,(attr,key)=>{
    if (!Object.hasOwn(pending,key)) return attr;
    const value=pending[key];
    delete pending[key];
    return value===null?"":' '+key+'="'+value+'"';
  });
  const extra=Object.entries(pending).filter(([,v])=>v!==null).map(([k,v])=>' '+k+'="'+v+'"').join("");
  return changed.replace(/\/?>$/,extra+"$&");
}

function replaceAll(xml,edits) {
  const result=[];
  let pos=0;
  for (const {start,end,text} of edits.sort((a,b)=>a.start-b.start || a.end-b.end)) {
    if (start<pos) throw Error("행열 범위가 겹쳐 변경하지 않았습니다.");
    result.push(xml.slice(pos,start),text);
    pos=end;
  }
  return result.join("")+xml.slice(pos);
}

export function changeDimensions(bytes,name,{axis,mode,range,value}) {
  if (!["row","column"].includes(axis) || !["size","show","standard"].includes(mode))
    throw Error("행이나 열과 작업을 선택하세요.");
  const row=axis==="row", show=mode==="show", standard=mode==="standard";
  const [first,last]=standard?[1,1]:lineBounds(axis,range);
  if (row && !standard && last-first>=4096) throw Error("행은 한 번에 4,096개까지 변경할 수 있습니다.");
  const size=show?null:parseSize(axis,value);
  const {zip,path,xml}=openSheet(bytes,name);
  const edits=[];
  let format,cols,data,sheetPrefix="",prefix="",previous=0,next=first;
  const tag=n=>xml.slice(n.start,n.tagEnd);
  const insert=(at,text)=>edits.push({start:at,end:at,text});
  const patch=(n,values)=>edits.push({start:n.start,end:n.tagEnd,text:attributes(tag(n),values)});
  const gap=end=>{
    if (show || next>end) return "";
    const out=[];
    if (row) {
      while(next<=end) out.push('<'+prefix+'row r="'+next+++'" ht="'+size+'" customHeight="1"/>');
    } else {
      out.push('<'+prefix+'col min="'+next+'" max="'+end+'" width="'+size+'" customWidth="1"/>');
      next=end+1;
    }
    return out.join("");
  };

  walk(xml,(n,parent)=>{
    assertWritable(n,parent);
    if (parent?.uri!==n.uri || !["http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "http://purl.oclc.org/ooxml/spreadsheetml/main"].includes(n.uri)) return;
    if (parent.name==="worksheet") {
      sheetPrefix=parent.prefix;
      if (n.name==="sheetFormatPr") {
        if (format) throw Error("시트 기본값이 중복되어 변경할 수 없습니다.");
        format=n;
      }
      if (n.name==="cols") {
        if (cols) throw Error("여러 열 정의 구간을 가진 시트는 지원하지 않습니다.");
        cols=n;
      }
      if (n.name==="sheetData") {
        if (data) throw Error("시트 데이터가 중복되어 변경할 수 없습니다.");
        data=n;
      }
    }
    if (standard || !(row ? n.name==="row" && parent.name==="sheetData" : n.name==="col" && parent.name==="cols")) return;
    const a=n.attrs;
    const min=Number(row?a.r:a.min),max=row?min:Number(a.max);
    if (!Number.isInteger(min) || !Number.isInteger(max) || min<=previous || max<min || max>(row?1048576:16384))
      throw Error("행열 번호가 없거나 겹쳐서 편집할 수 없습니다.");
    previous=max;
    prefix=parent.prefix;
    if (max<first) return;
    const missing=gap(Math.min(min-1,last));
    if (missing) insert(n.start,missing);
    if (min>last) return;
    next=max+1;
    const zero=Number(row?a.ht:a.width)===0;
    if (show && !zero && !["1","true"].includes(a.hidden)) return;
    const values=show ? {hidden:null} : row ? {ht:size,customHeight:1} : {width:size,customWidth:1,bestFit:null};
    if (show && zero) Object.assign(values,row?{ht:null,customHeight:null}:{width:null,customWidth:null});
    if (row || (min>=first && max<=last)) return patch(n,values);
    const original=tag(n);
    if (!original.endsWith("/>") && !/^<[^>]+>\s*<\/[^>]+>$/.test(xml.slice(n.start,n.end)))
      throw Error("확장 정보가 있는 열 구간을 나눌 수 없습니다.");
    const make=(from,to,updates={})=>attributes(original.replace(/\/?>$/,"/>"),{min:from,max:to,...updates});
    const pieces=[];
    if (min<first) pieces.push(make(min,first-1));
    pieces.push(make(Math.max(min,first),Math.min(max,last),values));
    if (max>last) pieces.push(make(last+1,max));
    edits.push({start:n.start,end:n.end,text:pieces.join("")});
  });
  if (!data) throw Error("시트 데이터를 찾을 수 없습니다.");
  prefix=sheetPrefix;
  if (standard) {
    const values=row ? {defaultRowHeight:size,customHeight:1} : {defaultColWidth:size};
    if (format) patch(format,values);
    else insert((cols??data).start,attributes("<"+prefix+'sheetFormatPr defaultRowHeight="15"/>',values));
  } else {
    if (show && row && ["true","1"].includes(format?.attrs.zeroHeight))
      throw Error("시트 전체의 기본 행이 숨겨져 있습니다.");
    const parent=row?data:cols;
    if (parent) prefix=parent.prefix;
    const remaining=gap(last);
    if (remaining) {
      if (!parent) insert(data.start,"<"+prefix+"cols>"+remaining+"</"+prefix+"cols>");
      else if (tag(parent).endsWith("/>"))
        edits.push({start:parent.start,end:parent.end,text:tag(parent).slice(0,-2)+">"+remaining+"</"+prefix+parent.name+">"});
      else insert(xml.lastIndexOf("</",parent.end-1),remaining);
    }
  }
  const updated=replaceAll(xml,edits);
  if (updated===xml) return bytes;
  const parts=Object.create(null);
  for (const part of zip.entries.keys()) parts[part]=part===path?strToU8(updated):zip.readEntryBytes(part);
  return zipSync(parts,{level:6});
}
