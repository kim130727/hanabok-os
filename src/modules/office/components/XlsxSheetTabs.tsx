import {useEffect,useLayoutEffect,useRef,useState,type KeyboardEvent,type MouseEvent} from "react";
import type {XlsxAsyncEditorApi} from "@betteroffice/xlsx-react";
import {useModalFocus} from "./useOfficeFocus";
import {copyName,selectTabs,sheetNameError,type TabAction,type TabInfo} from "../adapters/office/xlsxSheetTabs.js";
import {rectangle} from "../adapters/office/xlsxRangeEdit.js";

type Action=TabAction|"group";
export type TabDraft={api:XlsxAsyncEditorApi;version:string;name:string;action:Action;members:string[];range:string};
const labels={group:"그룹 시트 편집",rename:"시트 이름 변경",insert:"시트 추가",duplicate:"시트 복제",left:"왼쪽으로 이동",right:"오른쪽으로 이동",delete:"시트 삭제"};
const selector='[data-testid="xlsx-sheet-tabs"] [role="tab"][data-sheet-index]';
function tabOf(target:EventTarget|null) {
  return target instanceof Element?target.closest<HTMLButtonElement>(selector):null;
}
const tabName=(node:HTMLButtonElement)=>node.textContent??"";

export function useSheetTabs(info:TabInfo|null,enabled:boolean,dirty:()=>void,open:(action:Action,name:string,members:string[])=>void) {
  const root=useRef<HTMLDivElement>(null);
  const [group,updateGroup]=useState<string[]>([]);
  function setGroup(names:string[]) {
    if (group.length===names.length && group.every((name,i)=>name===names[i])) return;
    updateGroup(names);
    if (enabled) dirty();
  }
  const [menu,setMenu]=useState<{name:string;x:number;y:number}|null>(null);
  const visible=info?.visible.map(s=>s.name)??[];
  const active=()=>root.current?.querySelector<HTMLButtonElement>(selector+'[aria-selected="true"]');
  const current=()=>active()?.textContent??"";
  const buttons=()=>Array.from(root.current?.querySelectorAll<HTMLButtonElement>(selector)??[]).filter(b=>visible.includes(tabName(b)));
  useEffect(()=>{updateGroup(info?.group??[]);setMenu(null);},[info]);
  // The pinned editor renders even veryHidden tabs. Only expose eligible
  // tabs, including after a worker repaint. Keep the engine's active tab.
  useLayoutEffect(()=>{
    const el=root.current;
    if (!el || !info) return;
    const sync=()=>{
      const tabs=el.querySelectorAll<HTMLButtonElement>(selector);
      for (const tab of tabs) {
        const name=tabName(tab);
        tab.hidden=!visible.includes(name);
        tab.toggleAttribute("data-grouped",group.includes(name));
        tab.title=group.includes(name)?"그룹에 포함됨":"Ctrl 또는 Shift를 누르고 여러 시트 선택";
      }
      const selected=active();
      if (selected?.hidden) buttons()[0]?.click();
      if (selected && group.length && !group.includes(tabName(selected))) setGroup([]);
    };
    sync();
    const observer=new MutationObserver(records=>{
      if (records.some(record=>record.type==="attributes" || Array.from(record.addedNodes).some(n=>n instanceof Element && (n.matches('[role="tab"],[role="tablist"]') || n.querySelector(selector))))) sync();
    });
    observer.observe(el,{childList:true,subtree:true,attributes:true,attributeFilter:["aria-selected"]});
    return ()=>observer.disconnect();
  },[info,group,enabled]);
  const start=(action:Action,name=current())=>{
    if (enabled && visible.includes(name)) open(action,name,group);
    setMenu(null);
  };
  function toggle(tab:HTMLButtonElement,extend:boolean) {
    const next=selectTabs(visible,current(),group,tabName(tab),extend);
    setGroup(next.length>1?next:[]);
    tab.focus();
  }
  function context(tab:HTMLButtonElement) {
    const rect=tab.getBoundingClientRect();
    setMenu({name:tabName(tab),x:rect.left,y:rect.top});
  }
  const handlers={
    onContextMenuCapture(e:MouseEvent<HTMLDivElement>) {
      const tab=tabOf(e.target);
      if (!tab) return;
      e.preventDefault();e.stopPropagation();
      if (enabled) context(tab);
    },
    onDoubleClickCapture(e:MouseEvent<HTMLDivElement>) {
      const tab=tabOf(e.target);
      if (!tab) return;
      e.preventDefault();e.stopPropagation();
      start("rename",tabName(tab));
    },
    onClickCapture(e:MouseEvent<HTMLDivElement>) {
      const tab=tabOf(e.target);
      if (!tab) return;
      if (enabled && (e.ctrlKey || e.metaKey || e.shiftKey)) {
        e.preventDefault();e.stopPropagation();
        toggle(tab,e.shiftKey);
      } else setGroup([]);
    }
  };
  function key(e:KeyboardEvent<HTMLDivElement>) {
    const tab=tabOf(e.target);
    const page=e.ctrlKey && (e.key==="PageDown" || e.key==="PageUp");
    if (!tab && !page) return false;
    const list=buttons();
    if (!list.length) return false;
    const pos=list.indexOf(tab??active()!);
    const stop=()=>{e.preventDefault();e.stopPropagation();};
    if (page || ["ArrowRight","ArrowLeft","Home","End"].includes(e.key)) {
      stop();
      const index=e.key==="Home"?0:e.key==="End"?list.length-1:
        (pos+(["ArrowRight","PageDown"].includes(e.key)?1:-1)+list.length)%list.length;
      const next=list[index];
      if (enabled && e.shiftKey) toggle(next,true);
      else {next.click();next.focus();}
    } else if (tab && enabled) {
      if (e.key==="ContextMenu" || (e.shiftKey && e.key==="F10")) {stop();context(tab);}
      else if (e.key==="F2") {stop();start("rename",tabName(tab));}
      else if (e.key===" " && (e.ctrlKey || e.metaKey)) {stop();toggle(tab,false);}
      else if (e.key==="Escape") {stop();setGroup([]);}
    }
    return true;
  }
  const ui=<>
    {group.length>1 && <div className="flex flex-wrap items-center gap-2 border-b border-emerald-200 bg-emerald-50 px-3 py-1 text-xs text-emerald-950">
      <strong role="status" title={group.join(", ")}>시트 {group.length}개 선택</strong>
      <button type="button" className="rounded bg-emerald-800 px-3 py-1.5 font-semibold text-white" disabled={!enabled} onClick={()=>start("group")}>그룹 시트 편집</button>
      <button type="button" className="rounded border border-emerald-300 bg-white px-2 py-1.5" onClick={()=>setGroup([])}>그룹 해제</button>
      <span>일반 입력은 현재 시트에만 적용됩니다.</span>
    </div>}
    {menu && <SheetMenu {...menu} index={visible.indexOf(menu.name)} count={visible.length} locked={!!info?.locked}
      close={()=>setMenu(null)} start={action=>start(action,menu.name)}
      selectAll={()=>{setGroup(visible);setMenu(null);}}
      ungroup={group.length?()=>{setGroup([]);setMenu(null);}:undefined}/>}
  </>;
  return {root,handlers,key,ui,start,group};
}

function SheetMenu({name,x,y,start,index,count,locked,close,selectAll,ungroup}:{
  name:string;x:number;y:number;index:number;count:number;locked:boolean;close:()=>void;start:(action:Action)=>void;selectAll:()=>void;ungroup?:()=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  return <dialog ref={ref} aria-label={name+" 시트 메뉴"} onCancel={close} onClick={e=>{if(e.target===ref.current)close();}}
    onKeyDown={e=>{
      e.stopPropagation();
      if (!["ArrowDown","ArrowUp","Home","End"].includes(e.key)) return;
      e.preventDefault();
      const list=Array.from(e.currentTarget.querySelectorAll<HTMLButtonElement>("button:enabled"));
      const index=list.indexOf(document.activeElement as HTMLButtonElement);
      const next=e.key==="Home"?0:e.key==="End"?list.length-1:(index+(e.key==="ArrowUp"?-1:1)+list.length)%list.length;
      list[next]?.focus();
    }}
    style={{left:Math.max(4,Math.min(x,window.innerWidth-228)),bottom:Math.max(4,window.innerHeight-y+4),top:"auto",right:"auto",maxHeight:Math.max(100,y-12)}}
    className="fixed m-0 w-[220px] overflow-auto rounded-lg border border-slate-200 bg-white p-1 text-sm text-slate-800 shadow-xl backdrop:bg-transparent">
    <div className="truncate border-b border-slate-200 px-3 py-2 font-semibold text-emerald-900">{name}</div>
    <div role="menu" aria-label="시트 작업" className="[&>button]:block [&>button]:w-full [&>button]:rounded [&>button]:px-3 [&>button]:py-2 [&>button]:text-left [&>button:hover]:bg-slate-100 [&>button:focus-visible]:bg-blue-50 [&>button:disabled]:opacity-40">
      {(["rename","duplicate","insert","left","right"] as const).map(action=>
        <button key={action} role="menuitem" disabled={locked || action==="left"&&index===0 || action==="right"&&index===count-1}
          onClick={()=>start(action)}>{labels[action]}</button>)}
      <button role="menuitem" disabled={count<2} onClick={selectAll}>모든 가시 시트 선택</button>
      {ungroup && <button role="menuitem" onClick={ungroup}>그룹 해제</button>}
      <button role="menuitem" disabled={locked || count<=1} className="border-t border-slate-200 text-red-700" onClick={()=>start("delete")}>시트 삭제</button>
    </div>
    {(locked||count===1)&&<p className="px-3 py-1 text-xs text-slate-600">{locked?"통합 문서 구조가 보호되어 있습니다.":"마지막 가시 시트는 삭제할 수 없습니다."}</p>}
  </dialog>;
}

const field="mt-1 block w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm focus-visible:outline-2 focus-visible:outline-blue-700";
export function SheetDialog({draft,info,close,apply,saving}:{
  draft:TabDraft;info:TabInfo;saving:boolean;close:()=>void;apply:(value:string,range:string)=>Promise<void>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useModalFocus(ref);
  const {name,action,members}=draft;
  const names=info.sheets.map(s=>s.name);
  const group=action==="group",remove=action==="delete",rename=action==="rename",insert=action==="insert";
  const [value,setValue]=useState(rename?name:"");
  const [range,setRange]=useState(draft.range);
  const [busy,setBusy]=useState(false);
  const [error,setError]=useState("");
  let invalid="";
  if (group) {
    try {
      if (rectangle(range).count*members.length>4096) invalid="그룹 전체 4,096셀까지 입력하세요.";
    } catch(err) {invalid=(err as Error).message;}
  } else if (info.locked) invalid="통합 문서 구조가 보호되어 있습니다.";
  else if (rename||insert) invalid=sheetNameError(value,names,rename?name:undefined);
  else if (remove&&info.visible.length<=1) invalid="마지막 가시 시트는 삭제할 수 없습니다.";
  const disabled=!!invalid || busy || saving || (rename && value===name) || (group && !value);
  async function submit() {
    if (disabled) return;
    setBusy(true);
    try {await apply(value,range);close();}
    catch(err) {setBusy(false);setError(err instanceof Error?err.message:"시트를 편집할 수 없습니다.");}
  }
  return <dialog ref={ref} aria-label={labels[action]} onCancel={e=>{e.preventDefault();if(!busy)close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(420px,94vw)] max-h-[90vh] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form onSubmit={e=>{e.preventDefault();void submit();}} onChange={()=>setError("")}>
      <h2 className="border-b border-slate-200 px-5 py-4 text-lg font-bold">{labels[action]}</h2>
      <fieldset disabled={busy} className="min-w-0 space-y-4 p-5 text-sm">
        <div className="max-h-28 overflow-auto rounded-md bg-emerald-50 p-3 font-semibold text-emerald-900 break-words">
          {group?members.join(" · "):action==="duplicate"?name+" → "+copyName(name,names):name}
        </div>
        {group && <label className="block">공통 셀 범위
          <input className={field} value={range} maxLength={28} onChange={e=>setRange(e.target.value)}/>
        </label>}
        {(group||rename||insert)&&<label className="block">{group?"입력할 값 또는 수식":"시트 이름"}
          <input data-initial-focus className={field} value={value} onFocus={e=>e.target.select()}
            maxLength={group?32767:128} onChange={e=>setValue(e.target.value)}/>
        </label>}
        <p className="text-xs leading-5 text-slate-600">
          {group?"선택한 "+members.length+"개 시트의 같은 범위에 입력합니다. 수식은 한 셀씩 입력하세요.":
            (remove?"시트 내용이 삭제되고 참조 수식에 #REF! 오류가 생길 수 있습니다. ":"")+"적용 후 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다."}
        </p>
        {(invalid||error)&&<p role="alert" className="text-red-700">{invalid||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-5 py-3 text-sm font-semibold">
        <button type="button" disabled={busy} className="rounded-md px-4 py-2 hover:bg-slate-100" onClick={close}>취소</button>
        <button disabled={disabled} className={"rounded-md px-4 py-2 text-white disabled:opacity-40 "+(remove?"bg-red-700":"bg-[#1b3c73]")}>{remove?"삭제":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
