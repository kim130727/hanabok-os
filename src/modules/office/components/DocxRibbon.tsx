import {autoFields,autoKinds,type AutoKind} from "../adapters/office/docxAutoFields";
import {fields as infoFields,kinds as infoKinds,type Kind as InfoKind} from "../adapters/office/docxInfoFields";
import type {Mode as WrapMode} from "../adapters/office/docxPictureWrap";
import {actions as structureNames,commands as structureCommands,type Action as StructureAction} from "../adapters/office/docxStructure";
import {edges,sides,type Side} from "../adapters/office/docxBorders";
﻿import {
  ArrowLeft, ArrowRight, CheckCheck, Columns2, FileText, GalleryVerticalEnd,
  Grid2X2, LayoutGrid, Image, IndentDecrease, IndentIncrease, Link2, ListTree, MessageSquare,
  PanelRight, PanelTop, Pilcrow, Printer, Replace, RotateCw, Search, Settings2, Split,
  Table2, TextCursorInput, WrapText, X, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import { Group, moveFocus, RibbonMenu } from "./HomeRibbon";

interface Props {
  tab: string;
  onSections?: ()=>void;
  onStructure?: (action:StructureAction)=>void;
  onAccessibility?: ()=>void;
  onLanguage?: ()=>void;
  onMath?: ()=>void;
  onProtection?: ()=>void;
  onMailMerge?: ()=>void;
  onControls?: ()=>void;
  onComments?: ()=>void;
  onRevisions?: ()=>void;
  onNotes?: ()=>void;
  onIndex?: ()=>void;
  onToc?: ()=>void;
  onAutoField?: (kind:AutoKind)=>void;
  onInfoField?: (kind:InfoKind)=>void;
  onReferences?: ()=>void;
  onArrange?: ()=>void;
  onFloatingShape?: ()=>void;
  onEffects?: ()=>void;
  onFormat?: (insert:boolean)=>void;
  onAnchor?: ()=>void;
  onWrap?: (mode?:WrapMode)=>void;
  onTableData?: ()=>void;
  onTableStyle?: ()=>void;
  onBorders?: (side:Side)=>void;
  onCellSize?: ()=>void;
  onFloatTable?: ()=>void;
  onHeaders?: ()=>void;
  onLineNumbers?: ()=>void;
  onPageLayout?: ()=>void;
  onDirection?: () => void;
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  busy: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
}

export function DocxRibbon({ tab, actions, adapter, locked, busy, run, onDirection, onPageLayout, onSections, onCellSize, onStructure, onAccessibility, onLanguage, onMath, onProtection, onMailMerge, onControls, onComments, onRevisions, onNotes, onIndex, onToc, onAutoField, onInfoField, onReferences, onArrange, onFloatingShape, onEffects, onFormat, onAnchor, onWrap, onTableData, onTableStyle, onBorders, onFloatTable, onHeaders, onLineNumbers }: Props) {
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
      {onStructure && choices.some(a=>a[1]==="insertTable") &&
        <button type="button" className="hb-key" data-command="docx.449" disabled={locked}
          onClick={()=>onStructure("from")}>{structureNames.from}</button>}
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
        <Group title="일러스트">{key("insertImage",Image)}
          {onFormat&&<button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={()=>onFormat(true)}><PanelRight/>그림 파일 삽입</button>}
        </Group>
        {onFloatingShape&&<Group title="도형">
          <div className="hb-split">
            <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
              onClick={onFloatingShape}><LayoutGrid/>부동 도형</button>
            {onArrange&&<RibbonMenu label="도형 배열" className="hb-arrow" disabled={locked}>
              <button type="button" data-command="docx.520" onClick={onArrange}>선택 창</button>
            </RibbonMenu>}
          </div>
        </Group>}
        <Group title="링크·참조"><div className="hb-row">
          {key("insertLink",Link2)}
          <div className="hb-split">
            {key("insertTOC",ListTree)}
            {onToc&&<RibbonMenu label="목차 옵션" className="hb-arrow" disabled={locked}>
              <button type="button" aria-haspopup="dialog" onClick={onToc}><Settings2/>목차 설정</button>
              {onIndex&&<button type="button" aria-haspopup="dialog" onClick={onIndex}><Settings2/>색인과 참고문헌</button>}
              {onNotes&&<button type="button" aria-haspopup="dialog" onClick={onNotes}><Settings2/>각주와 미주</button>}
            </RibbonMenu>}
          </div>
          {onReferences&&<button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={onReferences}><Settings2/>상호 참조</button>}
        </div></Group>
        {onInfoField&&<Group title="필드">
          <div className="hb-split">
            <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
              onClick={()=>onInfoField("DOCPROPERTY")}><FileText/>문서 정보</button>
            <RibbonMenu label="문서 정보 필드 목록" className="hb-arrow" disabled={locked}>
              {infoKinds.map(kind=><button key={kind} type="button" data-command={infoFields[kind][1]}
                onClick={()=>onInfoField(kind)}>{infoFields[kind][0]} · {kind}</button>)}
            </RibbonMenu>
          </div>
          {onAutoField&&<div className="hb-split">
            <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
              onClick={()=>onAutoField("IF")}><FileText/>계산·자동</button>
            <RibbonMenu label="계산 및 자동 필드 목록" className="hb-arrow" disabled={locked}>
              {autoKinds.map(kind=><button key={kind} type="button" data-command={autoFields[kind][1]}
                onClick={()=>onAutoField(kind)}>{autoFields[kind][0]} · {kind}</button>)}
            </RibbonMenu>
          </div>}
        </Group>}
        {onMath&&<Group title="수식">
          <button type="button" className="hb-key hb-large" disabled={locked} aria-haspopup="dialog"
            onClick={onMath}><LayoutGrid/>수식 갤러리</button>
        </Group>}
        {onHeaders && <Group title="머리글">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.391"
            onClick={onHeaders}><Settings2/>머리글·바닥글</button>
        </Group>}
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
        {onSections && <Group title="구역">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.381"
            onClick={onSections}><Settings2/>구역 속성</button>
        </Group>}
        {onLineNumbers && <Group title="줄 번호">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.371"
            onClick={onLineNumbers}><ListTree/>줄 번호 설정</button>
        </Group>}
        <Group title="단락"><div className="hb-row">{key("outdent",IndentDecrease,false)}{key("indent",IndentIncrease,false)}</div>
          {key("paragraphSpacingDialog",Pilcrow,false)}</Group>
        <Group title="방향">{menu("문단 방향",TextCursorInput,options("setLtr","setRtl"))}</Group>
        {options("imageWrap").some(([,id,args]) => adapter.canExecute(id,args)) && <Group title="그림">{wrapping}</Group>}
      </>;
      case "mailings": return <Group title="병합">
        <button type="button" className="hb-key" disabled={locked||busy} aria-haspopup="dialog"
          onClick={onMailMerge}><PanelRight/>편지 병합</button>
      </Group>;
      case "developer": return <Group title="컨트롤">
        <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
          onClick={onControls}><PanelRight/>콘텐츠 컨트롤</button>
      </Group>;
      case "review": return <>
        {onAccessibility&&<Group title="접근성">
          <button type="button" className="hb-key" aria-haspopup="dialog" disabled={busy} data-command="docx.698"
            onClick={onAccessibility}><PanelRight/>접근성 검사</button>
        </Group>}
        {onLanguage&&<Group title="언어">
          <button type="button" className="hb-key" aria-haspopup="dialog" disabled={locked} data-command="docx.671"
            onClick={onLanguage}><PanelRight/>언어 검사</button>
        </Group>}
        <Group title="메모"><div className="hb-row">
          {key("commentsSidebar",MessageSquare)}
          {onComments&&<button type="button" className="hb-key" disabled={busy} aria-haspopup="dialog"
            onClick={onComments}><PanelRight/>댓글 관리</button>}
        </div></Group>
        <Group title="변경 내용 탐색"><div className="hb-row">
          {key("reviewPrevious",ArrowLeft)}{key("reviewNext",ArrowRight)}
          {onRevisions&&<button type="button" className="hb-key" disabled={busy} aria-haspopup="dialog"
            data-command="docx.590" onClick={onRevisions}><PanelRight/>변경 목록</button>}
        </div></Group>
        {onProtection&&<Group title="보호">
          <button type="button" className="hb-key" disabled={busy} aria-haspopup="dialog"
            onClick={onProtection}><Settings2/>문서 보호</button>
        </Group>}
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
        <Group title="구조">{menu("선택",Table2,table("select"))}
          {onStructure&&adapter.canExecute("tableAction","selectTable")&&<div className="hb-split">
            <button type="button" className="hb-key" data-command="docx.443" disabled={locked}
              onClick={()=>onStructure("range")}><Table2/>표 구조</button>
            <RibbonMenu label="표 구조 옵션" className="hb-arrow" disabled={locked}>
              {structureCommands.map((k,i)=><button type="button" key={k} data-command={"docx."+(441+i)}
                onClick={()=>onStructure(k)}>{structureNames[k]}</button>)}
            </RibbonMenu>
          </div>}
        </Group>
        <Group title="행·열">{menu("삽입",PanelTop,table("add"))}{menu("삭제",X,table("delete"))}</Group>
        <Group title="셀"><div className="hb-row">
          {[...table("merge"),...table("split")].map(a => item(a,Split,"hb-large"))}
        </div></Group>
        {onCellSize && <Group title="크기">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.401"
            onClick={onCellSize}><Settings2/>셀 크기</button>
        </Group>}
        {onFloatTable && <Group title="배치">
          <button type="button" className="hb-key hb-large" disabled={locked} data-command="docx.411"
            onClick={onFloatTable}><Settings2/>표 배치</button>
        </Group>}
        {onTableData && <Group title="데이터">
          <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={onTableData}><Settings2/>표 데이터</button>
        </Group>}
        {onTableStyle && <Group title="디자인">
          <button type="button" className="hb-key hb-large" disabled={locked} aria-haspopup="dialog"
            onClick={onTableStyle}><LayoutGrid/>표 스타일</button>
        </Group>}
        <Group title="서식">{onBorders?<div className="hb-split">
          <button type="button" className="hb-key" aria-label="셀 테두리" title="셀 테두리" disabled={locked}
            data-command="docx.421" onClick={()=>onBorders("top")}><Grid2X2/>테두리</button>
          <RibbonMenu label="테두리 옵션" className="hb-arrow" disabled={locked}>
            {table("border").map(a=>item(a))}
            <strong>셀 테두리 설정</strong>
            {edges.map((side,i)=><button type="button" key={side} data-command={"docx."+(421+i)}
              onClick={()=>onBorders(side)}>{sides[side]} 테두리</button>)}
          </RibbonMenu>
        </div>:menu("테두리",Grid2X2,table("border"))}</Group>
      </>;
      case "picture": return <>
        <Group title="서식">{menu("회전·반전",RotateCw,options("imageTransform"))}
          {onFormat&&<button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={()=>onFormat(false)}><PanelRight/>그림 서식</button>}
        </Group>
        {onEffects&&<Group title="효과">
          <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={onEffects}><LayoutGrid/>그림 효과</button>
        </Group>}
        <Group title="감싸기">{onWrap?<div className="hb-split">
          <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={()=>onWrap()}><WrapText/>그림 감싸기</button>
          <RibbonMenu label="텍스트 배치" className="hb-arrow" disabled={locked}>
            {options("imageWrap").map(a=>item(a))}
            <strong>감싸기 설정</strong>
            <button type="button" data-command="docx.461" onClick={()=>onWrap("wrapTopAndBottom")}>위아래 감싸기</button>
            <button type="button" data-command="docx.462" onClick={()=>onWrap("wrapThrough")}>통과 감싸기</button>
          </RibbonMenu>
        </div>:wrapping}</Group>
        {onAnchor&&<Group title="배치">
          <button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
            onClick={onAnchor}><Settings2/>그림 위치</button>
        </Group>}
        <Group title="속성">{key("imageProperties",Settings2)}</Group>
      </>;
    }
  }
  return <div className="hb-home hb-docx-tab" data-tab={tab} onKeyDown={moveFocus}
    onMouseDown={event => { if ((event.target as Element).closest("button")) event.preventDefault(); }}>
    {groups()}
  </div>;
}
