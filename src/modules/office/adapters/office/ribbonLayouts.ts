import type { officeCommands, RibbonAction } from "./ribbonCommands";

export type RibbonEngineKey = keyof typeof officeCommands;

export interface RibbonLayoutGroup {
  title: string;
  gallery?: "shapes";
  /** Visual style for rendering buttons in this group */
  layout?: "compact-rows" | "style-gallery" | "large-buttons";
  /** Labels referencing actions in `officeCommands[engine]` */
  actionLabels: readonly string[];
}

export interface RibbonTabSpec {
  key: string;
  label: string;
  groups: readonly RibbonLayoutGroup[];
}

/**
 * MS Office(Word / Excel / PowerPoint)의 익숙한 탭·그룹 배치에 맞춰
 * 현재 엔진에서 실제로 지원·연결된 명령만 1:1 매핑한 레이아웃 정의.
 * (독자적인 하나복 네이비 디자인과 MIT Lucide 아이콘만 사용)
 */
export const RIBBON_TAB_LAYOUTS: Record<RibbonEngineKey, readonly RibbonTabSpec[]> = {
  "betteroffice-docx": [
    {
      key: "home",
      label: "홈",
      groups: [], // HomeRibbon uses SDK ids and arguments.
    },
    // DocxRibbon groups actions by SDK id and payload, independent of translations.
    { key: "insert", label: "삽입", groups: [] },
    { key: "table", label: "표", groups: [] },
    { key: "picture", label: "그림", groups: [] },
    { key: "design", label: "디자인", groups: [] },
    { key: "layout", label: "레이아웃", groups: [] },
    { key: "review", label: "검토", groups: [] },
    { key: "view", label: "보기", groups: [] },
    { key: "mailings", label: "편지", groups: [] },
    { key: "developer", label: "개발", groups: [] },
  ],

  "betteroffice-xlsx": [
    {
      key: "home",
      label: "홈",
      groups: [], // HomeRibbon uses SDK ids and arguments.
    },
    // XlsxRibbon groups actions by SDK id and payload, independent of translations.
    { key: "insert", label: "삽입", groups: [] },
    { key: "formulas", label: "수식", groups: [] },
    { key: "data", label: "데이터", groups: [] },
    { key: "table", label: "표", groups: [] },
    { key: "review", label: "검토", groups: [] },
    { key: "view", label: "보기", groups: [] },
  ],

  "betteroffice-pptx": [
    {
      key: "home",
      label: "홈",
      groups: [], // HomeRibbon uses SDK ids and arguments.
    },
    // PptxRibbon groups actions by SDK id and payload, independent of translations.
    { key: "insert", label: "삽입", groups: [] },
    { key: "design", label: "디자인", groups: [] },
    { key: "review", label: "검토", groups: [] },
    { key: "view", label: "보기", groups: [] },
  ],
};

/**
 * 엔진의 `officeCommands[engine]` 전체 액션에서 label -> RibbonAction 맵을 생성한다.
 */
export function buildActionLookup(
  engineGroups: Record<string, readonly RibbonAction[]>,
): Map<string, RibbonAction> {
  const map = new Map<string, RibbonAction>();
  for (const list of Object.values(engineGroups)) {
    for (const action of list) {
      map.set(action[0], action);
    }
  }
  return map;
}
