import { lazy, Suspense } from "react";
import type { DocxEditorPanelProps } from "./DocxEditorPanel";
import type { SpreadsheetPanelProps } from "./SpreadsheetPanel";
import type { PptxEditorPanelProps } from "./PptxEditorPanel";

const Word = lazy(() => import("./DocxEditorPanel"));
const Sheet = lazy(() => import("./SpreadsheetPanel"));
const Slides = lazy(() => import("./PptxEditorPanel"));
const fallback = <div role="status">편집기 불러오는 중…</div>;

export function DocxEditorPanel(props: DocxEditorPanelProps) {
  return <Suspense fallback={fallback}><Word {...props} /></Suspense>;
}
export function SpreadsheetPanel(props: SpreadsheetPanelProps) {
  return <Suspense fallback={fallback}><Sheet {...props} /></Suspense>;
}
export function PptxEditorPanel(props: PptxEditorPanelProps) {
  return <Suspense fallback={fallback}><Slides {...props} /></Suspense>;
}
