import {
  LayoutGrid, Columns2, Download, FilePlus2, FileSpreadsheet, MessageSquare,
  PanelTop, Printer, Search, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import { Group, moveFocus, RibbonMenu } from "./HomeRibbon";

interface Props {
  tab: string;
  onMathFunctions?: ()=>void;
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  busy: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
}

export function XlsxRibbon({ tab, onMathFunctions, actions, adapter, locked, busy, run }: Props) {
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
      case "formulas": return <Group title="함수">
        <button type="button" className="hb-key hb-large" disabled={locked} aria-haspopup="dialog"
          onClick={onMathFunctions}><LayoutGrid/>함수 모음</button>
      </Group>;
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
