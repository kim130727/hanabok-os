/**
 * DOCX-05: 한국 교회·기관 실무용 DOCX 기본 양식 프리셋 생성기.
 * - `docx` 라이브러리는 사용자가 프리셋 문서를 생성할 때만 동적 import로 로드한다.
 * - 모든 본문과 표에 김정철고딕(`KimjungchulGothic`)을 기본 적용한다.
 */

export type DocxPresetKey = "blank" | "official" | "minutes" | "report" | "bulletin";

export interface DocxPresetMeta {
  key: DocxPresetKey;
  label: string;
  description: string;
}

export const DOCX_PRESETS: readonly DocxPresetMeta[] = [
  { key: "blank", label: "빈 문서", description: "제목과 빈 본문으로 시작" },
  { key: "official", label: "공문서", description: "문서번호·수신·발신·결재란 포함" },
  { key: "minutes", label: "회의록", description: "일시·장소·참석자·안건·결정사항" },
  { key: "report", label: "주간 사역 보고서", description: "금주 사역·차주 계획·기도제목 표" },
  { key: "bulletin", label: "주보 초안", description: "예배 순서·교회 소식·광고 구성" },
];

const FONT = "KimjungchulGothic";

export interface DocxPresetOptions {
  /** 머리글·바닥글 및 페이지 번호 포함 여부 (기본: blank 제외 true) */
  includeHeaderFooter?: boolean;
  /** 머리글 문구 (기본: 문서 제목) */
  headerText?: string;
  /** 첫 페이지 다르게 지정 (표지 페이지 번호 숨김, DOCX-093) */
  differentFirstPage?: boolean;
  /** 다단 레이아웃 단 수 (1~3단, DOCX-087) */
  columns?: 1 | 2 | 3;
  /** 용지 방향 (세로/가로, DOCX-071) */
  orientation?: "portrait" | "landscape";
  /** 용지 여백 프리셋 (보통/좁게/넓게, DOCX-072) */
  margins?: "normal" | "narrow" | "wide";
  /** 첫 문단에 첨부할 각주 텍스트 (DOCX-171) */
  footnoteText?: string;
  /** 한글 자간(twips, 예: 20 = 1pt, DOCX-021) */
  characterSpacing?: number;
  /** 장평(%, 예: 95 = 95%, DOCX-022) */
  scale?: number;
}

export async function buildDocxPresetBytes(
  preset: DocxPresetKey,
  title: string,
  options: DocxPresetOptions = {},
): Promise<Uint8Array> {
  const {
    Document,
    Footer,
    FootnoteReferenceRun,
    Header,
    HeadingLevel,
    Packer,
    PageNumber,
    PageOrientation,
    Paragraph,
    TextRun,
    Table,
    TableRow,
    TableCell,
    ShadingType,
    WidthType,
    AlignmentType,
  } = await import("docx");

  const today = new Date().toISOString().slice(0, 10);

  const p = (
    text: string,
    opts: {
      bold?: boolean;
      size?: number;
      align?: (typeof AlignmentType)[keyof typeof AlignmentType];
      spaceAfter?: number;
      heading?: (typeof HeadingLevel)[keyof typeof HeadingLevel];
      bulletLevel?: number;
      characterSpacing?: number;
      scale?: number;
    } = {},
  ) =>
    new Paragraph({
      alignment: opts.align,
      heading: opts.heading,
      keepNext: opts.heading !== undefined,
      widowControl: true,
      ...(opts.bulletLevel !== undefined ? { bullet: { level: opts.bulletLevel } } : {}),
      spacing: { after: opts.spaceAfter ?? 120 },
      children: [
        new TextRun({
          text,
          bold: opts.bold,
          size: opts.size ?? 22,
          font: FONT,
          ...(opts.characterSpacing ?? options.characterSpacing
            ? { characterSpacing: opts.characterSpacing ?? options.characterSpacing }
            : {}),
          ...(opts.scale ?? options.scale ? { scale: opts.scale ?? options.scale } : {}),
        }),
      ],
    });

  const kvRow = (label: string, value: string, isHeader = false) =>
    new TableRow({
      cantSplit: true,
      tableHeader: isHeader,
      children: [
        new TableCell({
          width: { size: 25, type: WidthType.PERCENTAGE },
          shading: { type: ShadingType.CLEAR, fill: isHeader ? "1B3C73" : "F1F5F9" },
          children: [p(label, { bold: true, size: 20, spaceAfter: 40 })],
        }),
        new TableCell({
          width: { size: 75, type: WidthType.PERCENTAGE },
          shading: isHeader ? { type: ShadingType.CLEAR, fill: "1B3C73" } : undefined,
          children: [p(value, { bold: isHeader, size: 20, spaceAfter: 40 })],
        }),
      ],
    });

  let children: Array<InstanceType<typeof Paragraph> | InstanceType<typeof Table>> = [];

  if (preset === "official") {
    children = [
      p("하나님나라복음 DNA NETWORK", { bold: true, size: 28, align: AlignmentType.CENTER, spaceAfter: 200, characterSpacing: 20 }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          kvRow("문서번호", `하나복-${today.slice(0, 4)}-001`),
          kvRow("시행일자", today),
          kvRow("수    신", "관계 부서 및 담당자"),
          kvRow("제    목", title),
        ],
      }),
      p("", { spaceAfter: 160 }),
      p("1. 주님의 평강이 섬기시는 사역 위에 가득하시기를 기원합니다."),
      p("2. 아래와 같이 안내(요청)드리오니 협조 부탁드립니다."),
      p("   가. 일시 및 장소: "),
      p("   나. 주요 내용: "),
      p("   다. 문의 및 회신: "),
      p("", { spaceAfter: 240 }),
      p("하나복오피스 발신", { bold: true, size: 24, align: AlignmentType.CENTER }),
    ];
  } else if (preset === "minutes") {
    children = [
      p(title, { bold: true, size: 30, align: AlignmentType.CENTER, spaceAfter: 200 }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          kvRow("회의 일시", `${today} 19:00`),
          kvRow("회의 장소", "세미나실 / 온라인"),
          kvRow("참 석 자", ""),
          kvRow("작 성 자", ""),
        ],
      }),
      p("", { spaceAfter: 140 }),
      p("1. 개회 및 기도", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
      p("2. 주요 안건 및 논의 내용", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - 안건 1: "),
      p(" - 안건 2: "),
      p("3. 결정 사항 및 후속 담당", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
      p("4. 폐회 및 차기 일정", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
    ];
  } else if (preset === "report") {
    children = [
      p(title, { bold: true, size: 28, align: AlignmentType.CENTER, spaceAfter: 180, heading: HeadingLevel.HEADING_1 }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          kvRow("보고 일자", today),
          kvRow("담당 부서", ""),
          kvRow("보 고 자", ""),
        ],
      }),
      p("", { spaceAfter: 140 }),
      p("1. 금주 사역 실적", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
      p("2. 차주 사역 계획", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
      p("3. 건의 및 협조 요청", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
      p("4. 기도 제목", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p(" - "),
    ];
  } else if (preset === "bulletin") {
    children = [
      p(title, { bold: true, size: 30, align: AlignmentType.CENTER, spaceAfter: 100, heading: HeadingLevel.HEADING_1 }),
      p(`${today} 주일 예배 주보`, { size: 20, align: AlignmentType.CENTER, spaceAfter: 220 }),
      p("■ 예배 순서", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          kvRow("순서", "담당", true),
          kvRow("경배와 찬양", "찬양팀"),
          kvRow("대표 기도", ""),
          kvRow("성경 봉독", ""),
          kvRow("말씀 선포", ""),
          kvRow("봉헌 및 축도", ""),
        ],
      }),
      p("", { spaceAfter: 160 }),
      p("■ 교회 소식 및 광고", { bold: true, size: 24, heading: HeadingLevel.HEADING_2 }),
      p("주일 오후 모임 및 부서 안내", { bulletLevel: 0 }),
      p("금주 기도 제목 및 심방 일정", { bulletLevel: 0 }),
      p("다음 주 봉사 위원 안내", { bulletLevel: 0 }),
    ];
  } else {
    children = [
      p(title, { bold: true, size: 28 }),
      p(""),
    ];
  }

  const includeHeaderFooter = options.includeHeaderFooter ?? preset !== "blank";
  const headerLabel = (options.headerText ?? title).trim() || "하나복오피스 문서";

  const sectionConfig: {
    properties?: {
      titlePage?: boolean;
      column?: { count: number; space: number; separate?: boolean };
    };
    headers?: { default: InstanceType<typeof Header> };
    footers?: { default: InstanceType<typeof Footer> };
    children: typeof children;
  } = { children };

  const sectionProps: {
    titlePage?: boolean;
    column?: { count: number; space: number; separate?: boolean };
    page?: {
      size?: { orientation: (typeof PageOrientation)[keyof typeof PageOrientation] };
      margin?: { top: number; right: number; bottom: number; left: number };
    };
  } = {};

  if (options.columns && options.columns > 1) {
    sectionProps.column = { count: options.columns, space: 708, separate: true };
  }

  if (options.orientation || options.margins) {
    const marginTwips =
      options.margins === "narrow" ? 720 : options.margins === "wide" ? 1800 : 1440;
    sectionProps.page = {
      ...(options.orientation
        ? {
            size: {
              orientation:
                options.orientation === "landscape"
                  ? PageOrientation.LANDSCAPE
                  : PageOrientation.PORTRAIT,
            },
          }
        : {}),
      ...(options.margins
        ? {
            margin: {
              top: marginTwips,
              right: marginTwips,
              bottom: marginTwips,
              left: marginTwips,
            },
          }
        : {}),
    };
  }

  if (includeHeaderFooter) {
    if (options.differentFirstPage) {
      sectionProps.titlePage = true;
    }
    sectionConfig.headers = {
      default: new Header({
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({
                text: `${headerLabel} · 하나복오피스`,
                font: FONT,
                size: 18,
                color: "64748B",
              }),
            ],
          }),
        ],
      }),
    };
    sectionConfig.footers = {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: "- ", font: FONT, size: 18, color: "64748B" }),
              new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: "475569" }),
              new TextRun({ text: " / ", font: FONT, size: 18, color: "64748B" }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 18, color: "475569" }),
              new TextRun({ text: " -", font: FONT, size: 18, color: "64748B" }),
            ],
          }),
        ],
      }),
    };
  }

  if (Object.keys(sectionProps).length > 0) {
    sectionConfig.properties = sectionProps;
  }

  const footnotes =
    options.footnoteText && options.footnoteText.trim().length > 0
      ? {
          1: {
            children: [
              new Paragraph({
                children: [new TextRun({ text: options.footnoteText.trim(), font: FONT, size: 18 })],
              }),
            ],
          },
        }
      : undefined;

  if (footnotes) {
    children.push(
      new Paragraph({
        spacing: { before: 80 },
        children: [
          new TextRun({ text: "※ 주석 참조", font: FONT, size: 20 }),
          new FootnoteReferenceRun(1),
        ],
      }),
    );
  }

  const doc = new Document({
    ...(footnotes ? { footnotes } : {}),
    styles: {
      default: {
        document: {
          run: {
            font: FONT,
            size: 22,
          },
        },
      },
    },
    sections: [sectionConfig],
  });

  const blob = await Packer.toBlob(doc);
  return new Uint8Array(await blob.arrayBuffer());
}
