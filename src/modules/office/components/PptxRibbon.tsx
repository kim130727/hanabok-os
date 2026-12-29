import {
  Copy, Download, FilePlus2, Image, Layers, MessageSquare,
  PaintBucket, PenLine, Table2, Trash2, Type, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import { Group, moveFocus, RibbonMenu, ShapeGallery } from "./HomeRibbon";

interface Props {
  tab: string;
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  busy: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
}

export function PptxRibbon({ tab, actions, adapter, locked, busy, run }: Props) {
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
  function tool(value: string, Icon: LucideIcon) {
    const action = actions.find(([, id, args]) =>
      id === "tool" && args && typeof args === "object" && "value" in args && args.value === value);
    return action && item(action, Icon, "hb-large");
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
        <Group title="슬라이드"><div className="hb-row">
          {key("insertSlide", FilePlus2)}{key("duplicateSlide", Copy)}{key("deleteSlide", Trash2)}
        </div></Group>
        <Group title="텍스트·그림"><div className="hb-row">
          {tool("textBox", Type)}{key("insertImage", Image)}
        </div></Group>
        <Group title="도형">
          <ShapeGallery actions={actions} adapter={adapter} locked={locked} run={run} className="hb-docx-menu" />
        </Group>
        <Group title="표">
          {menu("표 편집", Table2, options("tableInsert", "tableDelete"))}
        </Group>
      </>;
      case "design": return <>
        <Group title="도형 서식"><div className="hb-row">
          {menu("도형 채우기", PaintBucket, options("shapeFill"))}
          {menu("윤곽선", PenLine, options("shapeStrokeColor"))}
        </div></Group>
        <Group title="배치 순서"><div className="hb-row">
          {menu("배치 순서", Layers, options("zOrder"))}
          {key("deleteObject", Trash2)}
        </div></Group>
      </>;
      case "review": return <>
        <Group title="검토">{key("proposalsPanel", MessageSquare)}</Group>
      </>;
      case "view": return <>
        <Group title="확대/축소"><div className="hb-row">
          {options("zoom").map(a => item(a, undefined, "hb-choice"))}
        </div></Group>
        <Group title="내보내기">{key("exportPng", Download)}</Group>
      </>;
    }
  }
  return <div className="hb-home hb-pptx-tab" data-tab={tab} onKeyDown={moveFocus}
    onMouseDown={event => { if ((event.target as Element).closest("button")) event.preventDefault(); }}>
    {groups()}
  </div>;
}
