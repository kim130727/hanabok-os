import {strToU8,zipSync} from "fflate";
import {SaxesParser} from "saxes";
import {readZipEntries} from "./ooxmlPackage.js";

const workbook = "xl/workbook.xml";
const day = 86400;

// Locate only the direct workbook property, ignoring comments, extensions
// and unrelated attributes. Keep the rest of the source XML byte-for-byte.
function properties(zip) {
  const xml = new TextDecoder("utf-8",{fatal:true,ignoreBOM:true}).decode(zip.readEntryBytes(workbook));
  const parser = new SaxesParser({xmlns:true});
  let depth=0, prefix="", uri="", start=-1, end=-1, insert=-1, date1904=false;
  parser.on("opentag", tag => {
    if (++depth===1 && tag.local==="workbook") {
      prefix=tag.prefix ? tag.prefix+":" : "";
      uri=tag.uri;
      insert=parser.position;
    } else if (depth===2 && tag.uri===uri && insert>=0) {
      if (tag.local==="fileVersion" || tag.local==="fileSharing") insert=parser.position;
      if (tag.local==="workbookPr") {
        start=xml.lastIndexOf("<",parser.position-1);
        end=parser.position;
        date1904=["1","true"].includes(tag.attributes.date1904?.value);
      }
    }
  });
  parser.on("closetag",tag=>{
    if (depth===2 && tag.uri===uri && (tag.local==="fileVersion" || tag.local==="fileSharing")) insert=parser.position;
    depth--;
  });
  parser.write(xml).close();
  if (insert<0) throw Error("통합 문서의 날짜 체계를 확인할 수 없습니다.");
  return {xml,start,end,insert,prefix,date1904};
}

export function uses1904(bytes) {
  return properties(readZipEntries(bytes)).date1904;
}

// Changing this preference reinterprets serials, as in Excel. Shifting every
// numeric value here would also move non-dates, durations and formula results.
export function setDateSystem(bytes, next) {
  const zip=readZipEntries(bytes);
  const {xml,start,end,insert,prefix,date1904}=properties(zip);
  if (date1904===next) return bytes;
  const attr=' date1904="'+(next?"1":"0")+'"';
  let result;
  if (start===-1) {
    result=xml.slice(0,insert)+"<"+prefix+"workbookPr"+attr+"/>"+xml.slice(insert);
  } else {
    const tag=xml.slice(start,end);
    const flag=/\sdate1904\s*=\s*(?:"[^"]*"|'[^']*')/;
    const updated=flag.test(tag) ? tag.replace(flag,attr) : tag.replace(/\/?>$/,attr+"$&");
    result=xml.slice(0,start)+updated+xml.slice(end);
  }
  const parts=Object.create(null);
  for (const path of zip.entries.keys()) parts[path]=path===workbook ? strToU8(result) : zip.readEntryBytes(path);
  const output=zipSync(parts,{level:6});
  if (uses1904(output)!==next) throw Error("날짜 체계 변경을 확인할 수 없습니다.");
  return output;
}

// Use a calendar string instead of a bare serial for cross-workbook paste.
// Serial 60 has no Gregorian counterpart. Never construct a local-time Date.
export function calendarText(value, date1904) {
  if (!Number.isFinite(value) || value<(date1904?0:1) || value>=(date1904?2957004:2958466)) return null;
  const serial=Math.floor(value);
  const seconds=Math.round((value-serial)*day);
  if (seconds===day || Math.abs(value-serial-seconds/day)>1e-9) return null;
  const utc=date1904 ? Date.UTC(1904,0,1+serial) : Date.UTC(1899,11,31+serial-(serial>60?1:0));
  const iso=new Date(utc+seconds*1000).toISOString();
  const date=!date1904 && serial===60 ? "1900-02-29" : iso.slice(0,10);
  return seconds ? date+" "+iso.slice(11,19) : date;
}

export function elapsedDays(input) {
  const parts=/^([+-]?)(\d{1,8}):([0-5]\d)(?::([0-5]\d))?$/.exec(input);
  if (!parts) return null;
  const [,sign,h,m,s="0"]=parts;
  if (!sign && +h<24) return null;
  const seconds=Number(h)*3600+Number(m)*60+Number(s);
  return seconds<2958466*day ? (sign==="-"?-seconds:seconds)/day : null;
}

export function dateCommit(input, date1904=false) {
  const days=elapsedDays(input);
  if (days!==null) return {action:"replace",input:String(days)};
  // The engine accepts a space but not ISO's T. Do not drop an explicit
  // timezone offset or translate a timestamp through the browser's timezone.
  const iso=/^(\d{4})-(\d\d)-(\d\d)T(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.exec(input);
  if (iso && +iso[1]>=(date1904?1904:1900)) {
    const date=input.slice(0,10);
    const day=new Date(Date.UTC(+iso[1],+iso[2]-1,+iso[3]));
    if (date==="1900-02-29" || day.toISOString().slice(0,10)===date)
      return {action:"replace",input:input.replace("T"," ")};
  }
  return null;
}

export function negativeDisplay(value, pattern, date1904) {
  if (!(value<0) || !date1904 || !pattern) return null;
  const format=pattern.toLowerCase();
  const seconds=Math.round(-value*day);
  const two=n=>String(n).padStart(2,"0");
  if (/^\[h\]:mm(:ss)?$/.test(format)) {
    const time=Math.floor(seconds/3600)+":"+two(Math.floor(seconds/60)%60);
    return "-"+time+(format.endsWith("ss")?":"+two(seconds%60):"");
  }
  if (/^yyyy-mm-dd( hh:mm(:ss)?)?$/.test(format)) {
    const text=calendarText(-value,true);
    return text ? "-"+(text.length===10?text+" 00:00:00":text).slice(0,format.length) : null;
  }
  return null;
}
