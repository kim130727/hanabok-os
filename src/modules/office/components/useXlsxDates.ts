import { useEffect, useRef, useState, type KeyboardEvent, type RefObject } from "react";
import type {XlsxAsyncEditorApi, XlsxPluginSelection} from "@betteroffice/xlsx-react";
import {calendarText, elapsedDays, negativeDisplay} from "../adapters/office/xlsxDates.js";
import {readDestination, selectedCell} from "../adapters/office/xlsxIntegerFunctions";

type Api = XlsxAsyncEditorApi;
type Selection = NonNullable<XlsxPluginSelection>;

function single(selection:XlsxPluginSelection): selection is Selection {
  const cells=selection?.cells;
  return !!cells && !selection.chartId && cells.anchor.row===cells.focus.row && cells.anchor.col===cells.focus.col;
}

export function useXlsxDates(apiRef:RefObject<Api|null>, selection:RefObject<XlsxPluginSelection>,
  date1904:boolean, report:(message:string)=>void) {
  const pending=useRef<{api:Api; target:ReturnType<typeof selectedCell>; days:number}|null>(null);
  const [preview,setPreview]=useState("");
  const latest=useRef(0);
  useEffect(()=>{
    pending.current=null;
    setPreview("");
    return ()=>{latest.current++;};
  },[date1904]);

  function trackInput(input:string) {
    pending.current=null;
    const days=elapsedDays(input);
    const api=apiRef.current;
    if (days===null || !api || !single(selection.current)) return;
    const format=api.commands.getState("numberFormat").value;
    if (!format || format.kind==="automatic") pending.current={api,target:selectedCell(selection.current),days};
  }

  // A typed edit and host formatting are separate SDK operations. Never
  // format a different cell or an intervening edit, even if focus moved.
  async function formatDuration() {
    const request=pending.current;
    pending.current=null;
    if (!request || request.api!==apiRef.current) return;
    const {api,target,days}=request;
    try {
      const read=await api.readCells({ranges:[target]});
      if (!read?.ok || api!==apiRef.current) return;
      const {value,formula}=read.ranges[0].cells[0][0];
      if (formula!==null || value.kind!=="number" || Math.abs(value.value-days)>1e-10) return;
      const result=await api.applyEdits({expectVersion:read.version,steps:[{
        op:"setNumberFormat",target,format:{type:"custom",pattern:"[h]:mm:ss"},expect:{cells:[[{formula,value}]]}
      }]});
      if (!result?.ok) throw Error();
    } catch {
      if (api===apiRef.current) report("시간은 입력했지만 누적 시간 표시 형식을 적용하지 못했습니다.");
    }
  }

  // Excel can display negative dates in 1904 workbooks. WASM 0.6.1 draws
  // hashes, so report the signed Excel value beside the selected cell.
  async function previewSelection(current:XlsxPluginSelection, system:boolean) {
    const ticket=++latest.current;
    setPreview("");
    const api=apiRef.current;
    if (!system || !api || !single(current)) return;
    // Selection events precede the command store's formatting update.
    // Coalesce keyboard navigation before reading the settled cell.
    await new Promise(resolve=>setTimeout(resolve,80));
    if (ticket!==latest.current || api!==apiRef.current) return;
    try {
      const {cell,target}=await readDestination(api,current);
      if (ticket!==latest.current || api!==apiRef.current || cell.value.kind!=="number") return;
      const format=api.commands.getState("numberFormat").value;
      const pattern=format?.pattern || (format?.kind==="time" ? "[h]:mm:ss" : null);
      const display=negativeDisplay(cell.value.value,pattern,system);
      if (display) setPreview(target.range.a1+" · Excel 표시 "+display);
    } catch { /* Selection changed while reading. */ }
  }

  function copyDate(event:KeyboardEvent<HTMLDivElement>) {
    if (event.defaultPrevented || event.shiftKey || event.altKey || !(event.ctrlKey || event.metaKey) ||
        event.key.toLowerCase()!=="c" || (event.target instanceof HTMLElement &&
        event.target.closest('input,textarea,[contenteditable=true]'))) return;
    const api=apiRef.current, current=selection.current;
    if (!api || !single(current) || !api.commands.getState("copy").enabled || !navigator.clipboard?.writeText) return;
    const format=api.commands.getState("numberFormat").value;
    if (format?.kind!=="date" && !/^(yyyy[-/]mm[-/]dd|m{1,2}\/d{1,2}\/yy)/i.test(format?.pattern??"")) return;
    event.preventDefault();
    event.stopPropagation();
    void readDestination(api,current).then(async ({cell})=>{
      if (api!==apiRef.current) return;
      const text=cell.formula===null && cell.value.kind==="number" ? calendarText(cell.value.value,date1904) : null;
      if (text) await navigator.clipboard.writeText(text);
      else if (selection.current===current) await api.commands.execute("copy",null);
    }).catch(()=>report("날짜를 복사할 수 없습니다. 클립보드 권한을 확인하세요."));
  }
  return {preview,previewSelection,copyDate,trackInput,formatDuration};
}
