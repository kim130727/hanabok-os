import {inspectOoxmlPackage,readZipEntries} from "./ooxmlPackage.js";
import {parseCsvRows} from "./xlsxTransform";
import {recipients} from "./docxMailMerge";
import type {CellValue} from "exceljs";

function cellText(value:CellValue|undefined):string {
  if (value==null) return "";
  if (value instanceof Date) return value.toISOString().slice(0,10);
  if (typeof value!=="object") return String(value);
  if ("richText" in value) return value.richText.map(r=>r.text).join("");
  if ("text" in value) return value.text;
  if ("result" in value&&value.result!=null) return cellText(value.result);
  throw Error("오류 셀 또는 계산 결과가 없는 수식을 확인하세요.");
}

function csv(data:Uint8Array) {
  const src=new TextDecoder("utf-8",{fatal:true}).decode(data);
  let quoted=false,start=true,fields=1;
  for (let i=0;i<src.length;i++) {
    const c=src[i];
    if (quoted) {
      if (c!=='"') continue;
      if (src[i+1]==='"') {i++;continue;}
      if (src[i+1]&&!/[,\r\n]/.test(src[i+1])) throw Error("CSV 따옴표 뒤의 구분 기호를 확인하세요.");
      quoted=false;
    } else if (c==='"') {
      if (!start) throw Error("CSV 따옴표 위치를 확인하세요.");
      quoted=true;
    }
    start=/[,\r\n]/.test(c);
    if (start&&++fields>150000) throw Error("CSV 데이터 범위를 줄여 주세요.");
  }
  if (quoted) throw Error("CSV 따옴표가 닫히지 않았습니다.");
  return recipients(parseCsvRows(src,","));
}

export async function readMailList(file:File) {
  if (!file.size||file.size>5*1024*1024) throw Error("5 MB 이하의 CSV 또는 XLSX 파일을 선택하세요.");
  const bytes=new Uint8Array(await file.arrayBuffer());
  if (/\.csv$/i.test(file.name)) return csv(bytes);
  if (!/\.xlsx$/i.test(file.name)) throw Error("CSV 또는 XLSX 파일을 선택하세요.");
  readZipEntries(bytes,{maxTotalUncompressedBytes:20*1024*1024});
  const check=inspectOoxmlPackage(bytes,"xlsx");
  if (!check.ok||check.securityFlags.hasVbaMacros||check.securityFlags.hasOleObjects)
    throw Error("XLSX 구성과 포함된 개체를 확인하세요.");
  const ExcelJS=(await import("exceljs")).default;
  const book=new ExcelJS.Workbook();
  await book.xlsx.load(bytes.buffer);
  const sheet=book.worksheets.find(s=>s.state==="visible");
  if (!sheet) throw Error("표시된 워크시트가 없습니다.");
  if (sheet.rowCount>10000||sheet.columnCount>128||sheet.rowCount*sheet.columnCount>150000)
    throw Error("워크시트 데이터 범위를 줄여 주세요.");
  const rows:string[][]=[];
  for (let i=1;i<=sheet.rowCount;i++) {
    const row=sheet.getRow(i);
    rows.push(Array.from({length:row.cellCount},(_,j)=>cellText(row.getCell(j+1).value)));
  }
  return recipients(rows);
}
