import {useEffect,useRef,useState} from "react";
import {Layers,X} from "lucide-react";
import {actions,bounds,type Action} from "../adapters/office/docxShapeLayout";
import type {Item} from "../adapters/office/docxShapeLayoutXml";
import type {ShapeSource} from "../adapters/office/docxFloatingShapeXml";

const btn="rounded-md border border-slate-300 bg-white px-2 py-2 text-xs hover:bg-blue-50 disabled:opacity-40";
const pt=(value:number)=>Number((value/12700).toFixed(2));
function Preview({rows,ids,toggle}:{rows:Item[];ids:number[];toggle:(id:number)=>void}) {
  const scope=rows.find(r=>ids.includes(r.id))?.scope??rows.find(r=>!r.issue)?.scope;
  const visible=rows.filter(r=>!r.issue&&r.scope===scope);
  if (!visible.length) return null;
  const area=bounds(visible.map(r=>r.box));
  const scale=Math.min(260/Math.max(1,area.w),124/Math.max(1,area.h));
  return <svg viewBox="0 0 296 156" aria-label="같은 기준의 도형 위치와 쌓임 순서" role="img"
    className="block h-40 w-full rounded-lg border border-slate-200 bg-slate-50">
    {visible.reverse().map(row=>{
      const r=row.box,active=ids.includes(row.id);
      const x=148+(r.x-area.x-area.w/2)*scale,y=78+(r.y-area.y-area.h/2)*scale;
      return <g key={row.id} onClick={()=>toggle(row.id)} className="cursor-pointer">
        <title>{row.name}</title>
        <rect x={x} y={y} width={Math.max(2,r.w*scale)} height={Math.max(2,r.h*scale)} rx="2"
          strokeDasharray={row.count?"4 2":undefined} stroke={active?"#1d4ed8":"#64748b"}
          strokeWidth={active?2:1} fill={active?"#bfdbfe":"#e2e8f0"} fillOpacity=".85"/>
        <text x={x+3} y={y+12} fontSize="11" fill="#172554">{rows.indexOf(row)+1}</text>
      </g>;
    })}
  </svg>;
}

export function DocxShapeArrangeDialog({source,close,save}:{
  source:ShapeSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [layout,setLayout]=useState(()=>source.layout());
  const [ids,select]=useState<number[]>([]);
  const [dirty,mark]=useState(false);
  const [message,report]=useState("");
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector<HTMLInputElement>("input:enabled")?.focus();
    return ()=>dialog.close();
  },[]);
  const selected=layout.items.filter(r=>ids.includes(r.id));
  function toggle(id:number) {
    select(prev=>prev.includes(id)?prev.filter(i=>i!==id):[...prev,id]);
    report("");
  }
  function control(op:Action,disabled:boolean) {
    const [label,command]=actions[op];
    return <button type="button" className={btn} data-command={command} disabled={disabled} onClick={()=>{
      try {
        const next=layout.step(ids,op);
        setLayout(next);
        select(next.selection);
        mark(true);
        report("");
      } catch(err) {report((err as Error).message);}
    }}>{label}</button>;
  }
  const few=ids.length<2,none=!ids.length;
  return <dialog ref={ref} aria-label="도형 선택 창" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[42rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <div className="flex max-h-[94dvh] flex-col text-sm">
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <Layers size={18}/><h2 className="flex-1 text-base font-semibold">도형 선택 창</h2>
        <span aria-live="polite" className="text-xs">{ids.length}개 선택</span>
        <button type="button" aria-label="선택 창 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="flex min-h-0 flex-wrap gap-4 overflow-y-auto p-4">
        <section className="min-w-0 flex-1 basis-60">
          <h3 className="mb-2 font-semibold">앞에서 뒤로</h3>
          <div className="max-h-64 space-y-1 overflow-y-auto" data-command="docx.520" onKeyDown={e=>{
            const fields=Array.from(e.currentTarget.querySelectorAll<HTMLInputElement>("input:enabled"));
            const i=fields.indexOf(e.target as HTMLInputElement);
            if (i<0) return;
            const next=({ArrowDown:i+1,ArrowUp:i-1,Home:0,End:fields.length-1} as Record<string,number>)[e.key];
            if (next!==undefined) {e.preventDefault();fields[next]?.focus();}
          }}>
            {!layout.items.length&&<p>본문에 부동 도형이 없습니다.</p>}
            {layout.items.map((row,i)=>{
              const active=ids.includes(row.id);
              return <label key={i} className={"flex items-center gap-2 rounded-md border p-2 "+
                (active?"border-blue-500 bg-blue-50":"border-slate-200")}>
                <input type="checkbox" data-command="docx.511" aria-label={row.name} checked={active}
                  disabled={!!row.issue} onChange={()=>toggle(row.id)}/>
                <span className="min-w-0 break-all">{i+1}. {row.name}
                  <small className="block text-slate-600">{row.issue||
                    "문단 "+(row.paragraph!+1)+" · "+(row.plane?"글 뒤":"글 앞")+" · "+
                    (row.count?row.count+"개 묶음 · ":"")+pt(row.box.x)+", "+pt(row.box.y)+" pt"}</small>
                </span>
              </label>;
            })}
          </div>
          <p className="mt-2 text-xs text-slate-600">↑ ↓로 이동하고 스페이스로 여러 도형을 선택하세요.</p>
        </section>
        <section className="min-w-0 flex-1 basis-72 space-y-2">
          <Preview rows={layout.items} ids={ids} toggle={toggle}/>
          <p className="text-xs text-slate-600">같은 문단과 좌표 기준의 도형을 외곽선으로 표시합니다.</p>
          <div className="grid grid-cols-2 gap-1">
            {control("group",few||selected.some(r=>r.kind==="그룹"))}
            {control("ungroup",selected.length!==1||!selected[0].count)}
            {control("forward",none)}{control("backward",none)}
            {control("front",none)}{control("back",none)}
          </div>
          <div className="grid grid-cols-3 gap-1">
            {control("left",few)}{control("center",few)}{control("right",few)}
            {control("top",few)}{control("middle",few)}{control("bottom",few)}
          </div>
        </section>
      </div>
      {message&&<p className="px-4 pb-2 text-xs text-red-700" role="alert">{message}</p>}
      <footer className="flex items-center gap-2 border-t border-slate-200 p-3">
        <button type="button" className={btn} disabled={!dirty&&!ids.length} onClick={()=>{
          setLayout(source.layout());select([]);mark(false);report("");
        }}>초기화</button>
        <button type="button" className={btn+" ml-auto"} onClick={close}>취소</button>
        <button type="button" className="rounded-md bg-blue-700 px-3 py-2 text-xs text-white disabled:opacity-40"
          disabled={!dirty} onClick={()=>{
            try {save(source.arrangeCopy(layout));} catch(err) {report((err as Error).message);}
          }}>배열 사본 저장</button>
      </footer>
    </div>
  </dialog>;
}
