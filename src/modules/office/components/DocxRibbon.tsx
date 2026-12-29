import {
  ArrowLeft, ArrowRight, CheckCheck, Columns2, FileText, GalleryVerticalEnd,
  Grid2X2, Image, IndentDecrease, IndentIncrease, Link2, ListTree, MessageSquare,
  PanelTop, Pilcrow, Printer, Replace, RotateCw, Search, Settings2, Split,
  Table2, TextCursorInput, WrapText, X, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import { Group, moveFocus, RibbonMenu } from "./HomeRibbon";

interface Props {
  tab: string;
  onLineNumbers?: ()=>void;
  onPageLayout?: ()=>void;
  onDirection?: () => void;
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  busy: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
}

export function DocxRibbon({ tab, actions, adapter, locked, busy, run, onDirection, onPageLayout, onLineNumbers }: Props) {
  const options = (...ids: string[]) => actions.filter(([,id]) => ids.includes(id));
  function item(action: RibbonAction, Icon?: LucideIcon, cls = "", text = action[0]) {
    const [name,id,args,view] = action;
    const state = adapter.getCommandState(id,args);
    const pressed = state.mixed ? "mixed" : state.active;
    return <button key={name} type="button" className={"hb-key " + cls} data-command={id}
      aria-label={name} title={name} aria-pressed={pressed}
      disabled={(view ? busy : locked) || !state.enabled}
      onClick={() => void run(name,id,args)}>
      {Icon && <Icon/>}{text}
    </button>;
  }
  function key(id: string, Icon: LucideIcon, large = true) {
    const action = options(id)[0];
    return action && item(action, Icon, large ? "hb-large" : "");
  }
  function menu(label: string, Icon: LucideIcon, choices: RibbonAction[]) {
    return <RibbonMenu label={label} face={<><Icon/>{label}</>} className={tab === "table" ? "" : "hb-docx-menu"}
      disabled={!(onDirection && choices.some(a=>a[1]==="setRtl") && !locked) && !choices.some(([,id,args,view]) => !(view ? busy : locked) && adapter.canExecute(id,args))}>
      {choices.map(a => item(a))}
      {onDirection && choices.some(a=>a[1]==="setRtl") &&
        <button type="button" className="hb-key" data-command="docx.271" disabled={locked}
          onClick={onDirection}><Settings2/>글자 방향과 세로쓰기</button>}
    </RibbonMenu>;
  }
  const breaks = <div className="hb-row">
    {key("insertPageBreak", GalleryVerticalEnd)}
    {menu("구역 나누기", Columns2, options("insertSectionBreakNextPage","insertSectionBreakContinuous"))}
  </div>;
  const wrapping = menu("텍스트 배치", WrapText, options("imageWrap"));
  const table = (prefix: string) => options("tableAction").filter(a => String(a[2]).startsWith(prefix));
  function groups() {
    switch (tab) {
      case "insert": return <>
        <Group title="페이지">{breaks}</Group>
        <Group title="표">{menu("표 삽입", Table2, options("insertTable"))}</Group>
        <Group title="일러스트">{key("insertImage",Image)}</Group>
        <Group title="링크·참조"><div className="hb-row">
          {key("insertLink",Link2)}{key("insertTOC",ListTree)}
        </div></Group>
        <Group title="검토">{key("commentsSidebar",MessageSquare)}</Group>
      </>;
      case "design": return <>
        <Group title="문서 서식"><div className="hb-row">
          {options("paragraphStyle").map((a,i) => item(a,undefined,"hb-preview hb-design-"+i))}
        </div></Group>
        <Group title="단락 간격"><div className="hb-row">
          {options("lineSpacing").map(a => item(a,undefined,"hb-choice",String((a[2] as {value:number}).value / 240)))}
        </div>{key("paragraphSpacingDialog",Pilcrow,false)}</Group>
        <Group title="페이지 배경">{key("watermark",FileText)}</Group>
      </>;
      case "layout": return <>
        <Group title="페이지 설정"><div className="hb-row">{key("pageSetup",Settings2)}
          {onPageLayout && <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.361"
            onClick={onPageLayout}><Grid2X2/>격자와 제본</button>}
          {breaks}</div></Group>
        {onLineNumbers && <Group title="줄 번호">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.371"
            onClick={onLineNumbers}><ListTree/>줄 번호 설정</button>
        </Group>}
        <Group title="단락"><div className="hb-row">{key("outdent",IndentDecrease,false)}{key("indent",IndentIncrease,false)}</div>
          {key("paragraphSpacingDialog",Pilcrow,false)}</Group>
        <Group title="방향">{menu("문단 방향",TextCursorInput,options("setLtr","setRtl"))}</Group>
        {options("imageWrap").some(([,id,args]) => adapter.canExecute(id,args)) && <Group title="그림">{wrapping}</Group>}
      </>;
      case "review": return <>
        <Group title="메모">{key("commentsSidebar",MessageSquare)}</Group>
        <Group title="변경 내용 탐색"><div className="hb-row">
          {key("reviewPrevious",ArrowLeft)}{key("reviewNext",ArrowRight)}
        </div></Group>
        <Group title="변경 내용 처리"><div className="hb-row">
          {key("reviewAccept",CheckCheck)}{key("reviewReject",X)}
        </div></Group>
      </>;
      case "view": return <>
        <Group title="표시">{key("tableGridlines",Grid2X2)}</Group>
        <Group title="확대/축소"><div className="hb-row">
          {options("zoom").map(a => item(a,undefined,"hb-choice"))}
        </div></Group>
        <Group title="탐색"><div className="hb-row">{key("find",Search)}{key("replace",Replace)}</div></Group>
        <Group title="출력">{key("print",Printer)}</Group>
      </>;
      case "table": return <>
        <Group title="구조">{menu("선택",Table2,table("select"))}</Group>
        <Group title="행·열">{menu("삽입",PanelTop,table("add"))}{menu("삭제",X,table("delete"))}</Group>
        <Group title="셀"><div className="hb-row">
          {[...table("merge"),...table("split")].map(a => item(a,Split,"hb-large"))}
        </div></Group>
        <Group title="서식">{menu("테두리",Grid2X2,table("border"))}</Group>
      </>;
      case "picture": return <>
        <Group title="서식">{menu("회전·반전",RotateCw,options("imageTransform"))}</Group>
        <Group title="배치">{wrapping}</Group>
        <Group title="속성">{key("imageProperties",Settings2)}</Group>
      </>;
    }
  }
  return <div className="hb-home hb-docx-tab" data-tab={tab} onKeyDown={moveFocus}
    onMouseDown={event => { if ((event.target as Element).closest("button")) event.preventDefault(); }}>
    {groups()}
  </div>;
}
