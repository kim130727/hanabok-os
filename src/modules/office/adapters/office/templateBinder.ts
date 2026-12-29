/**
 * Hanabok Office — 다중 문서 형식 템플릿 데이터 바인딩 엔진 (Phase 5)
 *
 * 지원 바인딩 대상:
 * - HWP/HWPX: 누름틀 (`hwp_field`) -> `@rhwp/editor` hwpctrl PutFieldText 연동
 * - DOCX: Content Control 태그/매핑 (`docx_content_control`) -> `docx` 동적 생성 후 BetterOffice DOCX 편집
 * - XLSX: Named Range / 셀 주소 (`xlsx_named_range`, `xlsx_cell`) -> `exceljs` Defined Names & 셀 기록 후 BetterOffice XLSX 편집
 * - PPTX: 슬라이드 플레이스홀더 (`pptx_placeholder`) -> `pptxgenjs` 동적 생성 후 BetterOffice PPTX 편집
 * - HTML/MD: 전자주보·공지 슬롯 (`html_slot`)
 */

import type { TemplateSchemaJson } from "../../types/office";

export type TemplateBindingKind =
  | "hwp_field"
  | "docx_content_control"
  | "xlsx_named_range"
  | "xlsx_cell"
  | "pptx_placeholder"
  | "html_slot";

export interface TemplateFieldBindingSpec {
  target: string;
  kind?: string;
  format?: string;
}

export function defaultBindingKindForDocType(docType: string): TemplateBindingKind {
  switch (docType.toUpperCase()) {
    case "DOCX":
      return "docx_content_control";
    case "XLSX":
      return "xlsx_named_range";
    case "PPTX":
      return "pptx_placeholder";
    case "HTML":
    case "MD":
    case "TXT":
      return "html_slot";
    case "HWP":
    case "HWPX":
    default:
      return "hwp_field";
  }
}

export function bindingKindLabel(kind?: string): string {
  switch (kind) {
    case "docx_content_control":
      return "DOCX Content Control";
    case "xlsx_named_range":
      return "XLSX Named Range";
    case "xlsx_cell":
      return "XLSX 셀 주소";
    case "pptx_placeholder":
      return "PPTX 플레이스홀더";
    case "html_slot":
      return "HTML/MD 슬롯";
    case "hwp_field":
    default:
      return "HWP 누름틀";
  }
}

export function bindingPlaceholderForDocType(docType: string): string {
  switch (docType.toUpperCase()) {
    case "DOCX":
      return "Content Control 태그 (예: cc_event_name)";
    case "XLSX":
      return "Named Range 또는 셀 (예: BudgetTotal 또는 B4)";
    case "PPTX":
      return "슬라이드 플레이스홀더 (예: slide1_title)";
    case "HTML":
    case "MD":
      return "슬롯 키 (예: {{event_name}})";
    default:
      return "한글 누름틀 이름 (예: 행사명)";
  }
}

const blank = (v: unknown) => v == null || (typeof v === "string" && !v.trim());
const cellAddress = /^[A-Z]{1,3}[1-9]\d*$/i;
const escapeMarkup = (s:string) => s.replaceAll("&","&amp;").replaceAll("<","&lt;")
  .replaceAll(">","&gt;").replaceAll('"',"&quot;").replaceAll("'","&apos;");

export function formatBoundValue(value: unknown, format?: string): string {
  if (blank(value)) return "";
  if (format === "currency_krw" || format === "number") {
    const n = Number(value);
    if (!Number.isFinite(n)) throw new Error("유효한 숫자가 필요합니다.");
    return n.toLocaleString("ko-KR",{maximumFractionDigits:12}) + (format==="currency_krw"?"원":"");
  }
  if (format === "date_ko" || format === "date") {
    const day=String(value);
    const parsed=new Date(day+"T00:00:00Z");
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || !Number.isFinite(parsed.getTime()) ||
      parsed.toISOString().slice(0,10)!==day) throw new Error("올바른 날짜를 입력하세요.");
    return format==="date_ko" ? day.replace(/^(\d+)-(\d+)-(\d+)$/,"$1년 $2월 $3일") : day;
  }
  return String(value);
}

export function prepareTemplateBindings(params: Pick<BuildBoundParams,"schemaJson"|"bindingsJson"|"dataJson"|"docType">) {
  const {schemaJson:schema,bindingsJson:bindings,dataJson:data}=params;
  const type=params.docType.toUpperCase();
  const used=new Set<string>();
  const values:Record<string,unknown>=Object.create(null);
  for(const key of schema.required??[]) {
    if(!Object.hasOwn(schema.properties,key)) throw new Error("필수 필드 정의 누락: "+key);
  }
  const report=Object.entries(schema.properties).map(([key,prop],index)=>{
    const label=prop.title || key;
    const spec=Object.hasOwn(bindings,key)?bindings[key]:undefined;
    const required=schema.required?.includes(key);
    if(!key.trim() || ["__proto__","constructor","prototype"].includes(key)) throw new Error("잘못된 필드 키: "+key);
    if(required && !spec?.target?.trim()) throw new Error(label+" 필수 바인딩 대상이 없습니다.");
    const target=spec?.target?.trim() || key;
    const id=type==="XLSX"?target.toUpperCase():target;
    if(used.has(id)) throw new Error("중복 바인딩 대상: "+target);
    used.add(id);
    let kind=spec?.kind || defaultBindingKindForDocType(type);
    if(type==="XLSX" && cellAddress.test(target)) kind="xlsx_cell";
    if(kind!==defaultBindingKindForDocType(type) && !(type==="XLSX" && kind==="xlsx_cell"))
      throw new Error(label+" 문서 형식과 바인딩이 다릅니다.");
    if(kind==="xlsx_named_range" && (!/^[\p{L}_][\p{L}\d_.]{0,254}$/u.test(target) || /^(R|C|R\d+C\d+)$/i.test(target)))
      throw new Error("잘못된 이름 범위: "+target);
    if(kind==="xlsx_cell") {
      const match=/^([A-Z]{1,3})([1-9]\d*)$/.exec(id);
      if(!match || Number(match[2])>1048576 || (match[1].length===3 && match[1]>"XFD") ||
        (/^[ABC]$/.test(match[1]) && Number(match[2])<=Object.keys(schema.properties).length+2 && id!=="B"+(index+3)))
        throw new Error("범위 밖이거나 요약 표와 겹치는 셀: "+target);
    }
    const input=Object.hasOwn(data,key)?data[key]:undefined;
    let value=blank(input)?prop.default:input;
    const format=spec?.format || (prop.format==="date"?"date_ko":prop["x-widget"]==="currency"?"currency_krw":prop.type==="integer"?"number":undefined);
    if(blank(value)){
      if(required) throw new Error(label+" 필수값을 입력하세요.");
      value=undefined;
    } else {
      if(prop.type==="integer"){
        if(!/^[+-]?\d+$/.test(String(value).trim()) || !Number.isSafeInteger(Number(value)) ||
          Number(value)<(prop.minimum??-Infinity) || Number(value)>(prop.maximum??Infinity)) throw new Error(label+" 정수 범위를 확인하세요.");
        value=Number(value);
      } else if(prop.type==="boolean"){
        if(![true,false,"true","false"].includes(value as boolean)) throw new Error(label+" 참·거짓을 선택하세요.");
        value=String(value)==="true";
      } else if(typeof value!=="string" || (prop.enum && !prop.enum.includes(value))) throw new Error(label+" 값을 확인하세요.");
      if(prop.format==="date") formatBoundValue(value,"date");
      values[key]=value;
    }
    const formattedValue=formatBoundValue(value,format);
    if(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(target+label+formattedValue)) throw new Error("허용되지 않는 제어 문자입니다.");
    return {key,label,target,kind,format,formattedValue,source:value===undefined?"empty":blank(input)?"default":"input"};
  });
  return {values,report};
}

export function resolveFieldBindings(
  dataJson: Record<string, unknown>,
  bindingsJson: Record<string, TemplateFieldBindingSpec>
): Record<string, string> {
  const result: Record<string, string> = {};
  for (const [key, spec] of Object.entries(bindingsJson || {})) {
    if (!spec?.target) continue;
    if (dataJson[key] === undefined || dataJson[key] === null) continue;
    Object.defineProperty(result,spec.target,{value:formatBoundValue(dataJson[key],spec.format),enumerable:true,configurable:true});
  }
  return result;
}

export interface BuildBoundParams {
  docType: string;
  templateName: string;
  documentTitle: string;
  churchName: string;
  schemaJson: TemplateSchemaJson;
  bindingsJson: Record<string, TemplateFieldBindingSpec>;
  dataJson: Record<string, unknown>;
}

/**
 * 템플릿 입력값(dataJson)과 바인딩 규칙(bindingsJson)을 실제 오피스 바이너리(DOCX/XLSX/PPTX)로 합성한다.
 * 무거운 패키지는 해당 형식이 호출될 때만 동적 import()로 로드한다.
 */
export async function buildBoundOfficeBinary(
  params: BuildBoundParams
): Promise<{ bytes?: Uint8Array; textContent?: string; report: ReturnType<typeof prepareTemplateBindings>["report"] }> {
  const upperType = params.docType.toUpperCase();
  const {values,report}=prepareTemplateBindings(params);
  const rows=report.map(row=>({...row,rawValue:values[row.key]}));

  if (upperType === "DOCX") {
    const { Document, ImportedXmlComponent, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } =
      await import("docx");

    const tableRows = [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({
            width: { size: 28, type: WidthType.PERCENTAGE },
            children: [new Paragraph({ children: [new TextRun({ text: "항목", bold: true })] })],
          }),
          new TableCell({
            width: { size: 22, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({ children: [new TextRun({ text: "Content Control 태그", bold: true })] }),
            ],
          }),
          new TableCell({
            width: { size: 50, type: WidthType.PERCENTAGE },
            children: [new Paragraph({ children: [new TextRun({ text: "입력값", bold: true })] })],
          }),
        ],
      }),
      ...rows.map(
        (row) =>
          new TableRow({
            children: [
              new TableCell({
                children: [new Paragraph({ children: [new TextRun({ text: row.label, bold: true })] })],
              }),
              new TableCell({
                children: [new Paragraph({ children: [new TextRun({ text: row.target, italics: true })] })],
              }),
              new TableCell({
                children: [new Paragraph({children:[ImportedXmlComponent.fromXmlString(
                  '<w:sdt><w:sdtPr><w:alias w:val="'+escapeMarkup(row.label)+'"/><w:tag w:val="'+escapeMarkup(row.target)+
                  '"/><w:text w:multiLine="1"/></w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">'+
                  escapeMarkup(row.formattedValue).replace(/\r?\n/g,"</w:t><w:br/><w:t xml:space=\"preserve\">")+
                  '</w:t></w:r></w:sdtContent></w:sdt>'
                ) as unknown as InstanceType<typeof TextRun>]})],
              }),
            ],
          })
      ),
    ];

    const doc = new Document({
      title: params.documentTitle,
      creator: params.churchName,
      sections: [
        {
          children: [
            new Paragraph({
              text: `${params.churchName} — ${params.templateName}`,
              heading: HeadingLevel.HEADING_1,
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "문서 제목: ", bold: true }),
                new TextRun({ text: params.documentTitle }),
              ],
            }),
            new Paragraph({ text: "" }),
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: tableRows,
            }),
          ],
        },
      ],
    });

    const blob = await Packer.toBlob(doc);
    return { report, bytes: new Uint8Array(await blob.arrayBuffer()) };
  }

  if (upperType === "XLSX") {
    const ExcelJS = (await import("exceljs")).default;
    const workbook = new ExcelJS.Workbook();
    workbook.creator = params.churchName;
    const sheet = workbook.addWorksheet("템플릿 데이터");

    sheet.getCell("A1").value = `${params.churchName} — ${params.templateName}`;
    sheet.getCell("A1").font = { bold: true, size: 13 };
    sheet.getCell("A2").value = "항목";
    sheet.getCell("B2").value = "입력값";
    sheet.getCell("C2").value = "바인딩 (Named Range / 셀)";
    sheet.getRow(2).font = { bold: true };
    sheet.columns = [{ width: 24 }, { width: 32 }, { width: 26 }];

    rows.forEach((row, idx) => {
      const n=idx+3;
      const direct=row.kind==="xlsx_cell";
      sheet.getCell("A"+n).value=row.label;
      sheet.getCell("C"+n).value=row.target;
      function write(ref:string) {
        const cell=sheet.getCell(ref);
        cell.value=typeof row.rawValue==="number"?row.rawValue:row.formattedValue;
        if(row.format==="currency_krw") cell.numFmt='#,##0"원"';
        if(row.format==="number") cell.numFmt="#,##0";
      }
      write("B"+n);
      if(direct) write(row.target.toUpperCase());
      else workbook.definedNames.add("'템플릿 데이터'!$B$"+n,row.target);
    });

    const buffer = await workbook.xlsx.writeBuffer();
    return { report, bytes: new Uint8Array(buffer as ArrayBuffer) };
  }

  if (upperType === "PPTX") {
    const PptxGenJS = (await import("pptxgenjs")).default;
    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_16x9";
    pptx.title = params.documentTitle;
    pptx.author = params.churchName;

    const titleSlide = pptx.addSlide();
    titleSlide.background = { color: "1E1B4B" };
    titleSlide.addText(params.documentTitle, {
      x: 0.7,
      y: 1.8,
      w: 8.6,
      h: 1.2,
      fontSize: 32,
      bold: true,
      color: "FFFFFF",
    });
    titleSlide.addText(`${params.churchName} · ${params.templateName}`, {
      x: 0.7,
      y: 3.1,
      w: 8.6,
      h: 0.6,
      fontSize: 16,
      color: "C7D2FE",
    });

    for(let start=0;start<rows.length;start+=5) {
      const page=rows.slice(start,start+5);
      const master="FIELDS_"+start;
      pptx.defineSlideMaster({title:master,objects:page.map((row,i)=>({
        placeholder:{options:{name:row.target,objectName:row.target,type:"body" as const,x:3.1,y:0.9+i*0.9,w:6.4,h:0.8},text:""}
      }))});
      const slide=pptx.addSlide({masterName:master});
      slide.addText(params.templateName,{x:0.5,y:0.15,w:9,h:0.6,fontSize:21,bold:true,color:"1E293B"});
      page.forEach((row,i)=>{
        slide.addText(row.label,{x:0.5,y:0.9+i*0.9,w:2.5,h:0.8,fontSize:14,bold:true,color:"334155"});
        slide.addText(row.formattedValue,{placeholder:row.target,objectName:row.target,fontSize:15,fit:"shrink"});
      });
    }

    const out = (await pptx.write({ outputType: "arraybuffer" })) as ArrayBuffer;
    return { report, bytes: new Uint8Array(out) };
  }

  if (upperType === "HTML") {
    const itemsHtml = rows
      .map(
        (r) =>
          `<tr><th style="text-align:left;padding:8px;border:1px solid #e2e8f0;background:#f8fafc;">${escapeMarkup(r.label)}</th><td style="padding:8px;border:1px solid #e2e8f0;">${escapeMarkup(r.formattedValue)}</td></tr>`
      )
      .join("");
    return { report,
      textContent: `<article style="max-width:680px;margin:0 auto;font-family:sans-serif;line-height:1.6;">
  <h1>${escapeMarkup(params.documentTitle)}</h1>
  <p style="color:#64748b;">${escapeMarkup(params.churchName)} · ${escapeMarkup(params.templateName)}</p>
  <table style="width:100%;border-collapse:collapse;margin-top:16px;">${itemsHtml}</table>
</article>`,
    };
  }

  // MD / TXT / HWPX(메타 텍스트 백업)
  const mdLines = [
    `# ${params.documentTitle}`,
    "",
    `> ${params.churchName} · ${params.templateName}`,
    "",
    ...rows.map((r) => `- **${r.label}** (\`${r.target}\`): ${r.formattedValue}`),
  ];
  return { report, textContent: mdLines.join("\n") };
}
