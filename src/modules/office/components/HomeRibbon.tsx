import type {AutoFillTools} from "./XlsxAutoFillDialog";
import { useEffect, useId, useRef, useState, type ReactNode, type KeyboardEvent } from "react";
import {
  AlignCenter, AlignJustify, AlignLeft, AlignRight, ArrowDownToLine, ArrowUpDown, ArrowUpToLine,
  Bold, CaseSensitive, ChevronDown, ClipboardPaste, Copy, Eraser, Grid2X2, Highlighter,
  IndentDecrease, IndentIncrease, Italic, Layers, LayoutGrid, List, ListOrdered, PaintBucket,
  Paintbrush, PanelTop, Plus, Replace, Scissors, Search, Settings2, Shapes, Strikethrough,
  Subscript, Superscript, TextCursorInput, TextSelect, Trash2, Underline, WrapText, type LucideIcon,
} from "lucide-react";
import type { ChurchOfficeCommandAdapter } from "../adapters/office/commandAdapter";
import type { RibbonAction } from "../adapters/office/ribbonCommands";
import type { RibbonEngineKey } from "../adapters/office/ribbonLayouts";

type Tools = {
  actions: RibbonAction[];
  adapter: ChurchOfficeCommandAdapter;
  locked: boolean;
  run: (label: string, id: string, args: unknown) => Promise<void>;
};
type HomeProps = Tools & { engine: RibbonEngineKey; busy: boolean; onAdvancedFind?: ()=>void; onSpacing?: (mode:'spacing'|'tabs')=>void; onLists?: ()=>void; autoFillTools?: AutoFillTools; onPasteSpecial?: ()=>void; onNumberDetails?: ()=>void; onSheetAlignment?: ()=>void; onSheetBorders?: ()=>void; onStyles?: ()=>void; onScriptFonts?: (mode:'fonts'|'typography')=>void; underlineMenu?: ReactNode; sheetSizes?:ReactNode; extras?: ReactNode };

const icons: Record<string, LucideIcon> = {
  bold: Bold, italic: Italic, underline: Underline, strikethrough: Strikethrough,
  superscript: Superscript, subscript: Subscript, clearFormatting: Eraser,
  copy: Copy, cut: Scissors, paste: ClipboardPaste, paintFormat: Paintbrush,
  bulletList: List, numberedList: ListOrdered, indent: IndentIncrease, outdent: IndentDecrease,
  find: Search, findReplace: Search, replace: Replace, selectAll: TextSelect, insertSlide: Plus, duplicateSlide: Copy,
  deleteSlide: Trash2, textWrapping: WrapText, clearContents: Eraser,
};
const align: Record<string, LucideIcon> = {
  l: AlignLeft, left: AlignLeft, ctr: AlignCenter, center: AlignCenter,
  r: AlignRight, right: AlignRight, just: AlignJustify, both: AlignJustify,
};

export function moveFocus(event: KeyboardEvent<HTMLElement>) {
  if (event.target instanceof HTMLInputElement || event.defaultPrevented) return;
  if (event.key === "Tab" && event.currentTarget.classList.contains("hb-home")) {
    const group = (event.target as HTMLElement).closest(".hb-group");
    if (!group) return;
    const groups = [...event.currentTarget.querySelectorAll(".hb-group")];
    const step = event.shiftKey ? -1 : 1;
    for (let i = groups.indexOf(group) + step; groups[i]; i += step) {
      const next = [...groups[i].querySelectorAll<HTMLElement>("button:enabled,input:enabled")]
        .find(el => el.getClientRects().length && !el.closest("[popover]"));
      if (next) { event.preventDefault(); next.focus(); return; }
    }
    return;
  }
  const step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
  if (!step) return;
  const root = event.currentTarget;
  const items = [...root.querySelectorAll<HTMLElement>("button:enabled,input:enabled")]
    .filter(item => item.getClientRects().length && !item.closest("[popover]:not(:popover-open)"));
  const index = items.indexOf(event.target as HTMLElement);
  if (index < 0) return;
  event.preventDefault();
  event.stopPropagation();
  items[(index + step + items.length) % items.length].focus();
}

// The top layer escapes both the horizontal ribbon scroller and editor stacking contexts.
export function RibbonMenu({ label, children, face, disabled, onShow, className = "" }: {
  onShow?: ()=>void; label: string; children: ReactNode; face?: ReactNode; disabled?: boolean; className?: string;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const [open, setOpen] = useState(false);
  const wasOpen = useRef(false);
  const id = useId();
  useEffect(() => {
    const node = ref.current!;
    const sync = () => setOpen(node.matches(":popover-open"));
    const close = () => { if (node.matches(":popover-open")) node.hidePopover(); };
    window.addEventListener("resize", close);
    node.addEventListener("toggle", sync);
    return () => {
      node.removeEventListener("toggle", sync);
      window.removeEventListener("resize", close);
    };
  }, []);
  function show(keyboard: boolean) {
    const menu = ref.current!;
    if (menu.matches(":popover-open")) return menu.hidePopover();
    const rect = trigger.current!.getBoundingClientRect();
    onShow?.();
    menu.showPopover();
    menu.scrollTop = 0;
    menu.style.left = Math.max(4, Math.min(rect.left, innerWidth - menu.offsetWidth - 6)) + "px";
    menu.style.top = Math.max(4, Math.min(rect.bottom + 4, innerHeight - menu.offsetHeight - 6)) + "px";
    if (keyboard) menu.querySelector<HTMLElement>("button:enabled,input:enabled")?.focus();
  }
  return <>
    <button ref={trigger} type="button" className={"hb-key " + className}
      aria-label={label} title={label} aria-expanded={open} aria-controls={id}
      disabled={disabled}
      onPointerDown={() => { wasOpen.current = Boolean(ref.current?.matches(":popover-open")); }}
      onClick={event => {
        if (event.detail && wasOpen.current) ref.current?.hidePopover();
        else show(!event.detail);
      }}
      onKeyDown={event => {
        if (event.key === "ArrowDown") { event.preventDefault(); show(true); }
      }}>
      {face}<ChevronDown size={12} />
    </button>
    <div {...{ popover: "auto" }} id={id} ref={ref} className="hb-flyout" role="group" aria-label={label}
      onKeyDown={event => {
        if (event.key === "Escape") {
          event.preventDefault();
          ref.current?.hidePopover();
          trigger.current?.focus();
        } else moveFocus(event);
        event.stopPropagation();
      }}
      onClick={event => {
        if ((event.target as Element).closest("button")?.closest("[popover]") === ref.current) {
          ref.current?.hidePopover();
          if (!event.detail) trigger.current?.focus();
        }
      }}>{children}</div>
  </>;
}

export function Group({ title, children }: { title: string; children: ReactNode }) {
  return <section className="hb-group" aria-label={title}>
    <div className="hb-tools">{children}</div><span>{title}</span>
  </section>;
}

function Field({ adapter, run, locked, size = false, onScriptFonts }: Pick<Tools, "adapter" | "run" | "locked"> & { size?: boolean; onScriptFonts?: (mode:'fonts'|'typography')=>void }) {
  const id = size ? "fontSize" : "fontFamily";
  const label = size ? "글자 크기" : "글꼴";
  const options = size ? ["8","9","10","10.5","11","12","14","16","18","20","24","28","32","36","48","72"]
    : ["김정철고딕","김정철명조","김정철손글씨","맑은 고딕","굴림","바탕","Arial","Calibri","Times New Roman"];
  const state = adapter.getCommandState(id, size ? { points: 11 } : { family: options[0] });
  const [draft, set] = useState<string>();
  const current = state.value == null ? "" : String(state.value);
  const invalid = draft !== undefined && size && !(Number(draft) >= 1 && Number(draft) <= 400);
  function commit(raw: string) {
    const value = raw.trim();
    if (!value || (size && !(Number(value) >= 1 && Number(value) <= 400))) return;
    set(undefined);
    void run(label, id, size ? { points: Number(value) } : { family: value });
  }
  return <div className={"hb-field" + (size ? " hb-size" : "")}>
    <input aria-label={label} title={size ? "글자 크기 (1~400pt)" : "글꼴 검색"}
      placeholder={state.mixed ? "혼합" : size ? "크기" : label} disabled={locked || !state.enabled}
      aria-invalid={invalid} value={draft ?? current} onFocus={e => e.target.select()} onChange={e => set(e.target.value)}
      onBlur={() => set(undefined)} onKeyDown={e => {
        e.stopPropagation();
        if (e.nativeEvent.isComposing) return;
        if (e.key === "Escape") e.currentTarget.blur();
        if (e.key === "ArrowDown" && e.altKey) {
          e.preventDefault();
          e.currentTarget.parentElement?.querySelector("button")?.click();
        }
        if (e.key === "Enter") {
          e.preventDefault();
          commit(e.currentTarget.value);
        }
      }} />
    <RibbonMenu label={label + " 목록"} disabled={locked || !state.enabled}>
      {!size && onScriptFonts && <button type="button" className="hb-key" data-command="docx.291" disabled={locked} onClick={()=>onScriptFonts("fonts")}><Settings2/>스크립트별 글꼴</button>}
      {!size && onScriptFonts && <button type="button" className="hb-key" data-command="docx.301" disabled={locked} onClick={()=>onScriptFonts("typography")}><Settings2/>고급 문자 조판</button>}
      {options.filter(v => size || v.toLowerCase().includes(draft?.toLowerCase() ?? "")).map(v =>
        <button type="button" key={v} className="hb-key" aria-pressed={current === v}
          style={size ? undefined : { fontFamily: v }} onClick={() => commit(v)}>{v}</button>)}
    </RibbonMenu>
  </div>;
}

const colors = ["#172334","#1b3c73","#2563eb","#0891b2","#15803d","#7c3aed","#dc2626","#ea580c",
  "#ffffff","#e8f0fe","#93c5fd","#44b592","#bbf7d0","#e9d5ff","#fecaca","#fef3c7"];
const highlights = { yellow: "노랑", green: "녹색", cyan: "청록", magenta: "자홍", red: "빨강", none: "제거" };
function Color({ id, label, adapter, locked, run, doc }: Pick<Tools, "adapter" | "locked" | "run"> & {
  id: "textColor" | "highlightColor" | "fillColor" | "borderColor" | "shapeFill" | "shapeStrokeColor";
  label: string; doc: boolean;
}) {
  const highlight = id === "highlightColor";
  const [recent, setRecent] = useState(highlight ? "yellow" : id === "fillColor" ? "#e8f0fe" : "#1b3c73");
  const [custom, setCustom] = useState("#1b3c73");
  const payload = (color: string) => ({ color: color === "none" && !highlight ? null :
    doc && !highlight ? { rgb: color.slice(1).toUpperCase() } : color });
  const state = adapter.getCommandState(id, payload(recent));
  const disabled = locked || !state.enabled;
  const apply = (color: string) => {
    setRecent(color);
    void run(label, id, payload(color));
  };
  const Icon = highlight ? Highlighter : id === "textColor" ? CaseSensitive : id === "borderColor" ? Grid2X2 : PaintBucket;
  return <div className="hb-split">
    <button type="button" className="hb-key" disabled={disabled} title={label + " · " + recent}
      aria-label={label} onClick={() => apply(recent)}>
      <Icon /><i aria-hidden="true" style={{ background: recent === "none" ? "transparent" : recent }} />
    </button>
    <RibbonMenu label={label + " 선택"} disabled={disabled} className="hb-arrow">
      <strong>{label}</strong>
      <div className="hb-colors">{(highlight ? Object.keys(highlights) : colors).map(color => {
        const name = highlight ? highlights[color as keyof typeof highlights] : color;
        return <button key={color} type="button" title={name} aria-label={label + " " + name}
          aria-pressed={String(state.value).toLowerCase().replace("#","") === color.replace("#","")}
          style={{ background: color }} onClick={() => apply(color)}>{color === "none" && "×"}</button>;
      })}</div>
      {!highlight && <label>직접 색상 <input type="color" value={custom}
        onChange={event => setCustom(event.target.value)} /></label>}
      {!highlight && <button type="button" className="hb-key" onClick={() => apply(custom)}>선택한 색 적용</button>}
      {id.startsWith("shape") && <button type="button" className="hb-key" onClick={() => apply("none")}>{label} 없음</button>}
    </RibbonMenu>
  </div>;
}

const outlines: Record<string, string> = {
  rect: "M2 4H22V20H2Z", roundRect: "M6 4H18Q22 4 22 8V16Q22 20 18 20H6Q2 20 2 16V8Q2 4 6 4Z",
  ellipse: "M2 12a10 8 0 1 0 20 0a10 8 0 1 0 -20 0",
  triangle: "M12 2L22 21H2Z", rtTriangle: "M2 2L22 21H2Z", diamond: "M12 2L22 12L12 22L2 12Z",
  parallelogram: "M7 4H23L17 20H1Z", trapezoid: "M7 4H17L23 20H1Z",
  pentagon: "M12 2L22 9L18 21H6L2 9Z", hexagon: "M7 3H17L23 12L17 21H7L1 12Z",
  octagon: "M8 2H16L22 8V16L16 22H8L2 16V8Z",
  star5: "M12 1L15 8L23 9L17 15L19 23L12 19L5 23L7 15L1 9L9 8Z",
  rightArrow: "M2 8H13V3L23 12L13 21V16H2Z", leftArrow: "M22 8H11V3L1 12L11 21V16H22Z",
  upArrow: "M8 22V11H3L12 1L21 11H16V22Z", downArrow: "M8 2V13H3L12 23L21 13H16V2Z",
  chevron: "M2 4H15L22 12L15 20H2L9 12Z",
};

export function ShapeGallery({ actions, adapter, locked, run, className }: Tools & { className?: string }) {
  const shapes = actions.filter(([,id,args]) => id === "tool" && String((args as {value:string}).value).startsWith("shape:"));
  return <RibbonMenu label="도형 선택" face={<><Shapes /><span className="hb-hide-narrow">도형</span></>} disabled={locked} className={className}>
    <div className="hb-shapes">{shapes.map(([label,id,args]) =>
      <button type="button" className="hb-key" key={label} disabled={!adapter.canExecute(id,args)}
        onClick={() => void run(label,id,args)}>
          <svg viewBox="0 0 24 24" aria-hidden="true" fill="#e8f0fe" stroke="#1b3c73" strokeWidth="1.5">
            <path d={outlines[(args as {value:string}).value.slice(6)]} />
          </svg>{label}</button>)}</div>
  </RibbonMenu>;
}

export function HomeRibbon(props: HomeProps) {
  const { engine, actions, adapter, run, busy, locked, extras } = props;
  const doc = engine === "betteroffice-docx";
  const sheet = engine === "betteroffice-xlsx";
  const slides = !doc && !sheet;
  const byId = (id: string) => actions.filter(a => a[1] === id);
  function key(action: RibbonAction, icon?: LucideIcon, text?: string, cls = "") {
    const [label,id,args,view] = action;
    const state = adapter.getCommandState(id,args);
    const Icon = icon ?? icons[id];
    const toggle = ["bold","italic","underline","strikethrough","superscript","subscript","alignment",
      "horizontalAlignment","verticalAlignment","bulletList","numberedList","paragraphStyle","textWrapping","tool"].includes(id);
    return <button type="button" className={"hb-key " + cls} title={label} aria-label={label}
      key={label} data-command={id} disabled={(view ? busy : locked) || !state.enabled}
      aria-pressed={toggle ? state.mixed ? "mixed" : Boolean(state.active) : undefined}
      onClick={() => void run(label,id,args)}>
      {Icon && <Icon />}{text ?? (!Icon && label)}
    </button>;
  }
  const button = (id: string, text?: string, icon?: LucideIcon, cls?: string) => {
    const action = byId(id)[0];
    return action && key(action,icon,text,cls);
  };
  const list = (...ids: string[]) => ids.flatMap(byId).map(a => key(a,undefined,a[0]));
  const menu = (name: string, ...ids: string[]) => <RibbonMenu label={name} face={name}
    disabled={!ids.flatMap(byId).some(([,id,args,view]) => !(view ? busy : locked) && adapter.canExecute(id,args))}>
    {list(...ids)}
  </RibbonMenu>;
  const tint = (id: Parameters<typeof Color>[0]["id"], label: string) =>
    <Color {...props} doc={doc} id={id} label={label} />;
  const alignment = byId(sheet ? "horizontalAlignment" : "alignment").map(a => key(a,align[(a[2] as {value:string}).value]));
  const tools = byId("tool");
  const tool = (value: string) => tools.find(([, ,args]) => args && typeof args === "object" && "value" in args && args.value === value)!;
  const styles = byId("paragraphStyle");
  const activeStyle = styles.find(([, id, args]) => adapter.getCommandState(id, args).active)?.[0] ?? "본문";
  return <div className="hb-home" data-engine={engine} onKeyDown={moveFocus}
    onMouseDown={e => { if ((e.target as Element).closest("button")) e.preventDefault(); }}>
    <Group title="클립보드">
      <div className="hb-split">
        {button("paste", "", ClipboardPaste, "hb-paste")}
        <RibbonMenu label="붙여넣기 옵션" disabled={locked} className="hb-arrow">
          {sheet && props.onPasteSpecial && <button type="button" className="hb-key" data-command="xlsx.991"
            disabled={locked} aria-haspopup="dialog" onClick={props.onPasteSpecial}><Settings2/>선택 붙여넣기</button>}
          {list("paste", sheet ? "pastePlainText" : "pasteAsPlainText")}
        </RibbonMenu>
      </div>
      {button("cut")}{button("copy")}
      {sheet && button("paintFormat", undefined, undefined, "hb-hide-narrow")}
    </Group>
    {slides && <Group title="슬라이드">
      {button("insertSlide", "", PanelTop)}
      {button("duplicateSlide")}
      {button("deleteSlide")}
    </Group>}
    {doc && <Group title="스타일">
      <RibbonMenu label="스타일 목록" face={<span className="truncate">{activeStyle}</span>} disabled={locked} className="hb-style-trigger">
        {props.onStyles && <button type="button" className="hb-key" disabled={locked} data-command="docx.311" onClick={props.onStyles}><Settings2/>스타일 관리</button>}
        {list("paragraphStyle")}
      </RibbonMenu>
    </Group>}
    <Group title="글꼴">
      <Field {...props}/>
      <Field {...props} size/>
      {!doc && byId("fontSizeStep").map((a,i) => key(a,undefined,i ? "A−" : "A+","hb-hide-narrow"))}
      {button("bold")}{button("italic")}{button("underline")}{doc && props.underlineMenu}{button("strikethrough")}
      {doc && <>{button("superscript", undefined, undefined, "hb-hide-narrow")}{button("subscript", undefined, undefined, "hb-hide-narrow")}</>}
      {tint("textColor","글자색")}
      {doc && tint("highlightColor","형광펜")}
      {doc && button("clearFormatting")}
      {sheet && <>
        {tint("fillColor","채우기 색")}
        <RibbonMenu label="테두리" face={<Grid2X2/>} disabled={locked}>
          {props.onSheetBorders && <button type="button" className="hb-key" data-command="xlsx.951"
            disabled={locked} aria-haspopup="dialog" onClick={props.onSheetBorders}><Settings2/>테두리 상세</button>}
          {list("borderPreset")}<strong>선 종류</strong>{list("borderStyle")}
        </RibbonMenu>
        {tint("borderColor","테두리 색")}
      </>}
    </Group>
    <Group title={sheet ? "맞춤" : "단락"}>
      {alignment}
      {sheet && byId("verticalAlignment").map((a,i) => key(a,[ArrowUpToLine,AlignCenter,ArrowDownToLine][i]))}
      {sheet && button("textWrapping")}
      {sheet && menu("병합","merge")}
      {sheet && props.onSheetAlignment && <button type="button" className="hb-key" data-command="xlsx.961"
        title="맞춤과 병합" aria-label="맞춤과 병합" aria-haspopup="dialog" disabled={locked}
        onClick={props.onSheetAlignment}><Settings2/></button>}
      {doc && <>
        <RibbonMenu label="줄간격" face={<ArrowUpDown />} disabled={locked || (!props.onSpacing && !byId("lineSpacing").some(([,id,args])=>adapter.canExecute(id,args)))}>
          {list("lineSpacing")}
          {props.onSpacing && <button type="button" className="hb-key" data-command="docx.341" onClick={()=>props.onSpacing?.("spacing")}>
            <Settings2/>문단 간격 세부 설정
          </button>}
          {props.onSpacing && <button type="button" className="hb-key" data-command="docx.351" onClick={()=>props.onSpacing?.("tabs")}>
            <Settings2/>탭 정지점
          </button>}
        </RibbonMenu>
        {button("bulletList")}
        <div className="hb-split">
          {button("numberedList")}
          {props.onLists && <RibbonMenu label="번호 매기기 옵션" disabled={locked}>
            <button type="button" className="hb-key" data-command="docx.331" onClick={props.onLists}><ListOrdered/>고급 목록 번호</button>
          </RibbonMenu>}
        </div>
        {button("outdent", undefined, undefined, "hb-hide-narrow")}{button("indent", undefined, undefined, "hb-hide-narrow")}
      </>}
    </Group>
    {sheet && <Group title="표시 형식">
      <RibbonMenu label="숫자 형식" face="숫자 형식" disabled={locked}>
        {props.onNumberDetails && <button type="button" className="hb-key" data-command="xlsx.971" disabled={locked}
          aria-haspopup="dialog" onClick={props.onNumberDetails}><Settings2/>숫자 형식 세부</button>}
        {list("numberFormat")}
      </RibbonMenu>
      {byId("decimalPlaces").map((a,i) => key(a,undefined,i ? ".0−" : ".00+","hb-hide-narrow"))}
    </Group>}
    {sheet && props.onStyles && <Group title="스타일">
      <button type="button" className="hb-key hb-large" data-command="xlsx.941" aria-haspopup="dialog"
        disabled={locked} onClick={props.onStyles}><LayoutGrid/>셀 스타일</button>
    </Group>}
    {sheet && props.sheetSizes && <Group title="셀">{props.sheetSizes}</Group>}
    {slides ? <Group title="그리기·정렬">
      {key(tool("select"),TextCursorInput)}{key(tool("textBox"),CaseSensitive)}
      <ShapeGallery {...props}/>
      {tint("shapeFill","도형 채우기")}{tint("shapeStrokeColor","윤곽선")}
      <RibbonMenu label="배치 순서" face={<Layers/>} disabled={locked}>{list("zOrder")}</RibbonMenu>
      {button("deleteObject","",Trash2)}
    </Group> : <Group title="편집">
      {doc ? <>{button("find","")}{button("replace","")}
        {props.onAdvancedFind&&<button type="button" className="hb-key" disabled={locked} aria-haspopup="dialog"
          data-command="docx.681" onClick={props.onAdvancedFind}><Settings2/>상세 찾기</button>}
        {button("selectAll","")}</>
        : <>{sheet && props.autoFillTools && <div className="hb-split">
          <button type="button" className="hb-key" aria-label="자동 채우기" aria-haspopup="dialog"
            disabled={locked} onClick={()=>props.autoFillTools?.open("extend")}><ArrowDownToLine/>채우기</button>
          <RibbonMenu label="채우기 옵션" disabled={locked} className="hb-arrow">
            {props.autoFillTools.modes.map(([mode,label],i)=><button key={mode} type="button" className="hb-key"
              data-command={"xlsx."+(1001+i)} aria-haspopup="dialog" disabled={locked}
              onClick={()=>props.autoFillTools?.open(mode)}>{label}</button>)}
          </RibbonMenu>
        </div>}{button("findReplace","")}{button("clearContents","")}</>}
    </Group>}
    {extras && <Group title="하나복"><RibbonMenu label="하나복 도구" face="도구" className="hb-extra">
      <div className="hb-extras" onClick={e => e.stopPropagation()}>{extras}</div>
    </RibbonMenu></Group>}
  </div>;
}
