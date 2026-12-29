/**
 * PPTX 테마·비율 프리셋 생성기 (`pptxgenjs` 동적 로딩, PPTX-011/012/016/111).
 * 모든 텍스트에 김정철고딕(`KimjungchulGothic`)과 하나복 브랜드 팔레트를 기본 적용한다.
 */

export type PptxPresetKey = "blank-16x9" | "hanabok-navy" | "worship-sermon" | "standard-4x3" | "chart-report";

export interface PptxPresetMeta {
  key: PptxPresetKey;
  label: string;
  aspect: "16:9" | "4:3";
  description: string;
}

export const PPTX_PRESETS: readonly PptxPresetMeta[] = [
  { key: "blank-16x9", label: "와이드 16:9 기본", aspect: "16:9", description: "제목 슬라이드 1장 (16:9)" },
  { key: "hanabok-navy", label: "하나복 네이비 보고", aspect: "16:9", description: "표지·요약표·마무리 3장 구성" },
  { key: "worship-sermon", label: "예배·설교 발표", aspect: "16:9", description: "찬양·말씀 본문·기도 제목 3장" },
  { key: "standard-4x3", label: "표준 4:3 회의", aspect: "4:3", description: "4:3 비율 회의·교육 자료" },
  { key: "chart-report", label: "재정·통계 차트 보고", aspect: "16:9", description: "OOXML 네이티브 막대 차트 슬라이드" },
];

const FONT = "KimjungchulGothic";

export async function buildPptxPresetBytes(
  preset: PptxPresetKey,
  title: string,
): Promise<Uint8Array> {
  const mod = await import("pptxgenjs");
  const PptxGenJS = (mod.default ?? mod) as unknown as new () => {
    layout: string;
    author: string;
    title: string;
    addSlide(): {
      background?: { color: string };
      slideNumber?: Record<string, unknown>;
      addText(text: string, opts: Record<string, unknown>): void;
      addNotes(notes: string): void;
      addShape(shapeName: string, opts: Record<string, unknown>): void;
      addTable(rows: Array<Array<string | { text: string; options?: Record<string, unknown> }>>, opts: Record<string, unknown>): void;
      addChart(type: string, data: Array<{ name: string; labels: string[]; values: number[] }>, opts: Record<string, unknown>): void;
    };
    write(opts: { outputType: "uint8array" }): Promise<Uint8Array>;
  };

  const pptx = new PptxGenJS();
  pptx.layout = preset === "standard-4x3" ? "LAYOUT_4x3" : "LAYOUT_16x9";
  pptx.author = "Hanabok Office";
  pptx.title = title;

  if (preset === "chart-report") {
    return buildPptxChartSlideBytes(
      title || "부서별 현황 보고",
      "집행액(만원)",
      ["선교부", "교육부", "봉사부", "청년부"],
      [520, 380, 290, 240],
    );
  }

  const is4x3 = preset === "standard-4x3";
  const slideW = is4x3 ? 10 : 10;

  if (preset === "hanabok-navy") {
    const s1 = pptx.addSlide();
    s1.background = { color: "1B3C73" };
    s1.addText(title, {
      x: 0.8,
      y: 1.8,
      w: 8.4,
      h: 1.2,
      fontFace: FONT,
      fontSize: 34,
      bold: true,
      color: "FFFFFF",
      align: "center",
    });
    s1.addText("하나님나라복음 DNA NETWORK · 하나복오피스", {
      x: 0.8,
      y: 3.2,
      w: 8.4,
      h: 0.5,
      fontFace: FONT,
      fontSize: 16,
      color: "CBD5E1",
      align: "center",
    });
    s1.addNotes("표지 슬라이드: 발표 주제 및 담당자 소개");

    const s2 = pptx.addSlide();
    s2.background = { color: "FFFFFF" };
    s2.slideNumber = { x: 9.1, y: 5.2, fontFace: FONT, fontSize: 10, color: "64748B" };
    s2.addShape("rect", {
      x: 0.6,
      y: 1.15,
      w: 8.8,
      h: 0.05,
      fill: { color: "1B3C73" },
      line: { color: "1B3C73", width: 0 },
    });
    s2.addText("주요 안건 및 보고 내용", {
      x: 0.6,
      y: 0.5,
      w: 8.8,
      h: 0.6,
      fontFace: FONT,
      fontSize: 24,
      bold: true,
      color: "1B3C73",
    });
    s2.addText("• 핵심 사항 1\n• 핵심 사항 2\n• 향후 일정 및 협조 요청", {
      x: 0.8,
      y: 1.35,
      w: 8.4,
      h: 1.5,
      fontFace: FONT,
      fontSize: 16,
      color: "334155",
      valign: "top",
    });
    s2.addTable(
      [
        [
          { text: "구분", options: { bold: true, color: "FFFFFF", fill: { color: "1B3C73" }, fontFace: FONT } },
          { text: "주요 내용", options: { bold: true, color: "FFFFFF", fill: { color: "1B3C73" }, fontFace: FONT } },
          { text: "담당", options: { bold: true, color: "FFFFFF", fill: { color: "1B3C73" }, fontFace: FONT } },
        ],
        [
          { text: "사역 보고", options: { fontFace: FONT, fill: { color: "F8FAFC" } } },
          { text: "금주 핵심 진행 현황", options: { fontFace: FONT, fill: { color: "F8FAFC" } } },
          { text: "담당 부서", options: { fontFace: FONT, fill: { color: "F8FAFC" } } },
        ],
        [
          { text: "차주 계획", options: { fontFace: FONT } },
          { text: "예정 일정 및 협조 사항", options: { fontFace: FONT } },
          { text: "기획팀", options: { fontFace: FONT } },
        ],
      ],
      {
        x: 0.8,
        y: 3.0,
        w: 8.4,
        colW: [1.8, 4.8, 1.8],
        fontSize: 13,
        border: { type: "solid", color: "CBD5E1", pt: 1 },
      },
    );

    const s3 = pptx.addSlide();
    s3.background = { color: "F8FAFC" };
    s3.addShape("line", {
      x: 2.2,
      y: 3.15,
      w: 5.6,
      h: 0,
      line: { color: "1B3C73", width: 2 },
    });
    s3.addText("감사합니다", {
      x: 0.8,
      y: 2.1,
      w: 8.4,
      h: 1.0,
      fontFace: FONT,
      fontSize: 34,
      bold: true,
      color: "1B3C73",
      align: "center",
    });
  } else if (preset === "worship-sermon") {
    const s1 = pptx.addSlide();
    s1.background = { color: "0F172A" };
    s1.addText(title, {
      x: 0.8,
      y: 1.9,
      w: 8.4,
      h: 1.2,
      fontFace: FONT,
      fontSize: 34,
      bold: true,
      color: "FFFFFF",
      align: "center",
    });
    s1.addText("주일 예배 · 말씀 선포", {
      x: 0.8,
      y: 3.2,
      w: 8.4,
      h: 0.5,
      fontFace: FONT,
      fontSize: 16,
      color: "94A3B8",
      align: "center",
    });

    const s2 = pptx.addSlide();
    s2.background = { color: "0F172A" };
    s2.addText("성경 봉독", {
      x: 0.8,
      y: 0.6,
      w: 8.4,
      h: 0.6,
      fontFace: FONT,
      fontSize: 22,
      bold: true,
      color: "44B592",
    });
    s2.addText("본문 말씀을 입력하세요.", {
      x: 0.8,
      y: 1.6,
      w: 8.4,
      h: 3.2,
      fontFace: FONT,
      fontSize: 24,
      color: "F8FAFC",
      valign: "top",
    });

    const s3 = pptx.addSlide();
    s3.background = { color: "0F172A" };
    s3.addText("함께 기도합시다", {
      x: 0.8,
      y: 1.8,
      w: 8.4,
      h: 1.0,
      fontFace: FONT,
      fontSize: 30,
      bold: true,
      color: "FFFFFF",
      align: "center",
    });
  } else {
    const s1 = pptx.addSlide();
    s1.addText(title, {
      x: 0.8,
      y: is4x3 ? 2.4 : 1.8,
      w: slideW - 1.6,
      h: 1.2,
      fontFace: FONT,
      fontSize: 32,
      bold: true,
      color: "1B3C73",
      align: "center",
    });
  }

  const out = await pptx.write({ outputType: "uint8array" });
  return new Uint8Array(out);
}

/**
 * 실제 OOXML 막대 차트(`ppt/charts/chart1.xml`)가 포함된 1장 PPTX 프레젠테이션을 생성한다 (PPTX-161).
 */
export async function buildPptxChartSlideBytes(
  title: string,
  seriesName: string,
  labels: string[],
  values: number[],
): Promise<Uint8Array> {
  const mod = await import("pptxgenjs");
  const PptxGenJS = (mod.default ?? mod) as unknown as new () => {
    layout: string;
    author: string;
    title: string;
    addSlide(): {
      background?: { color: string };
      slideNumber?: Record<string, unknown>;
      addText(text: string, opts: Record<string, unknown>): void;
      addChart(type: string, data: Array<{ name: string; labels: string[]; values: number[] }>, opts: Record<string, unknown>): void;
    };
    write(opts: { outputType: "uint8array" }): Promise<Uint8Array>;
  };

  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "Hanabok Office";
  pptx.title = title;
  const s = pptx.addSlide();
  s.background = { color: "FFFFFF" };
  s.addText(title, {
    x: 0.6,
    y: 0.4,
    w: 8.8,
    h: 0.6,
    fontFace: FONT,
    fontSize: 24,
    bold: true,
    color: "1B3C73",
  });
  s.addChart(
    "bar",
    [{ name: seriesName, labels, values }],
    {
      x: 0.8,
      y: 1.2,
      w: 8.4,
      h: 3.8,
      barDir: "col",
      chartColors: ["1B3C73"],
      showValue: true,
    },
  );
  const out = await pptx.write({ outputType: "uint8array" });
  return new Uint8Array(out);
}
