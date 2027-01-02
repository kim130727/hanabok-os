import type {FilterTools} from "./XlsxFilterDialog";
import type {SortBy} from "../adapters/office/xlsxSortDetails.js";
import {
  Filter, ArrowUpDown, Settings2, LayoutGrid, Columns2, Download, FilePlus2, FileSpreadsheet, MessageSquare,
  PanelRight, PanelTop, Printer, Search, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import { Group, moveFocus, RibbonMenu } from "./HomeRibbon";

interface Props {
  tab: string;
  onXlsxTable?: ()=>void;
  filterTools?: FilterTools;
  onSortDetails?: (by:SortBy)=>void;
  onCalculation?: ()=>void;
  onDefinedNames?: ()=>void;
  onMathFunctions?: ()=>void;
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  busy: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
}

export function XlsxRibbon({ tab, onXlsxTable, filterTools, onSortDetails, onCalculation, onDefinedNames, onMathFunctions, actions, adapter, locked, busy, run }: Props) {
  const options = (...ids: string[]) => actions.filter(([, id]) => ids.includes(id));
  function item(action: RibbonAction, Icon?: LucideIcon, cls = "", text = action[0]) {
    const [name, id, args, view] = action;
    const state = adapter.getCommandState(id, args);
    const pressed = state.mixed ? "mixed" : state.active;
    return <button key={name} type="button" className={"hb-key " + cls} data-command={id}
      aria-label={name} title={name} aria-pressed={pressed}
      disabled={(view ? busy : locked) || !state.enabled}
      onClick={() => void run(name, id, args)}>
      {Icon && <Icon />}{text}
    </button>;
  }
  function key(id: string, Icon: LucideIcon, large = true) {
    const action = options(id)[0];
    return action && item(action, Icon, large ? "hb-large" : "");
  }
  function menu(label: string, Icon: LucideIcon, choices: RibbonAction[]) {
    return <RibbonMenu label={label} face={<><Icon />{label}</>} className="hb-docx-menu"
      disabled={!choices.some(([, id, args, view]) => !(view ? busy : locked) && adapter.canExecute(id, args))}>
      {choices.map(a => item(a))}
    </RibbonMenu>;
  }
  function groups() {
    switch (tab) {
      case "table": return <Group title="구조">
        <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked || !onXlsxTable}
          onClick={onXlsxTable}><PanelRight/>표 구조</button>
      </Group>;
      case "data": return <Group title="정렬 및 필터">
        <div className="hb-split">
          <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked}
            onClick={()=>onSortDetails?.("value")}><ArrowUpDown/>정렬 상세</button>
          <RibbonMenu label="정렬 옵션" disabled={locked} className="hb-arrow">
            {([["cellColor","셀 색상 정렬"],["fontColor","글자색 정렬"],["icon","아이콘 정렬"],["custom","사용자 지정 목록 정렬"]] as const)
              .map(([mode,label],i)=><button key={mode} type="button" className="hb-key" disabled={locked}
                data-command={"xlsx."+(1011+i)} aria-haspopup="dialog" onClick={()=>onSortDetails?.(mode)}>{label}</button>)}
          </RibbonMenu>
        </div>
        {filterTools&&<div className="hb-split">
          <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked}
            onClick={()=>filterTools.open("blank")}><Filter/>고급 필터</button>
          <RibbonMenu label="고급 필터 옵션" disabled={locked} className="hb-arrow">
            {filterTools.modes.slice(0,10).map(([mode,label],i)=><button key={mode} type="button" className="hb-key"
              data-command={"xlsx."+(1021+i)} aria-haspopup="dialog" disabled={locked}
              onClick={()=>filterTools.open(mode)}>{label}</button>)}
            <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked}
              onClick={()=>filterTools.open("clear")}>고급 필터 해제</button>
          </RibbonMenu>
        </div>}
        {filterTools&&<div className="hb-split">
          <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked}
            onClick={()=>filterTools.open("today")}><Filter/>날짜 필터</button>
          <RibbonMenu label="날짜 필터 옵션" disabled={locked} className="hb-arrow">
            {filterTools.modes.slice(10).map(([mode,label],i)=><button key={mode} type="button" className="hb-key"
              data-command={"xlsx."+(1031+i)} aria-haspopup="dialog" disabled={locked}
              onClick={()=>filterTools.open(mode)}>{label}</button>)}
          </RibbonMenu>
        </div>}
      </Group>;
      case "insert": return <>
        <Group title="행·열"><div className="hb-row">
          {menu("행", PanelTop, options("insertRows", "deleteRows"))}
          {menu("열", Columns2, options("insertColumns", "deleteColumns"))}
        </div></Group>
        <Group title="시트 관리"><div className="hb-row">
          {key("insertSheet", FilePlus2)}
          {menu("시트", FileSpreadsheet, options("renameSheet", "deleteSheet", "moveSheet"))}
        </div></Group>
      </>;
      case "formulas": return <><Group title="함수">
        <button type="button" className="hb-key hb-large" disabled={locked} aria-haspopup="dialog"
          onClick={onMathFunctions}><LayoutGrid/>함수 모음</button>
      </Group>
      {onDefinedNames&&<Group title="이름">
        <button type="button" data-command="xlsx.861" className="hb-key hb-large" disabled={busy} aria-haspopup="dialog"
          onClick={onDefinedNames}><PanelRight/>이름 관리자</button>
      </Group>}
      {onCalculation&&<Group title="계산">
        <button type="button" data-command="xlsx.901" className="hb-key hb-large" disabled={locked} aria-haspopup="dialog"
          onClick={onCalculation}><Settings2/>계산 옵션</button>
      </Group>}</>;
      case "review": return <>
        <Group title="검색">{key("findReplace", Search)}</Group>
        <Group title="검토">{key("proposalsPanel", MessageSquare)}</Group>
      </>;
      case "view": return <>
        <Group title="확대/축소"><div className="hb-row">
          {options("zoom").map(a => item(a, undefined, "hb-choice"))}
        </div></Group>
        <Group title="내보내기·인쇄"><div className="hb-row">
          {key("exportPng", Download)}{key("print", Printer)}
        </div></Group>
      </>;
    }
  }
  return <div className="hb-home hb-xlsx-tab" data-tab={tab} onKeyDown={moveFocus}
    onMouseDown={event => { if ((event.target as Element).closest("button")) event.preventDefault(); }}>
    {groups()}
  </div>;
}
