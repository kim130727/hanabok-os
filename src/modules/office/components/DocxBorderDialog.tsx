import {useEffect,useRef,useState} from "react";
import {Grid2X2,X} from "lucide-react";
import {blank,borderPlan,edges,segments,sides,styles,winner,type Draft,type Line,type Side} from "../adapters/office/docxBorders";
import type {BorderSource} from "../adapters/office/docxBorderXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const paths={top:"M20 16H180",bottom:"M20 104H180",left:"M20 16V104",right:"M180 16V104",
  tl2br:"M20 16L180 104",tr2bl:"M180 16L20 104"};
const rgb=(line:Line)=>line.color==="auto"?"#172554":"#"+line.color;
const describe=(line:Line)=>line.style==="none"?"미지정":line.style==="nil"?"선 없음":
  (styles[line.style]??line.style)+" "+line.pt+"pt "+(line.theme?"강조 "+line.theme.slice(-1):line.color==="auto"?"자동":rgb(line));

function Stroke({side,line}:{side:Side;line:Line}) {
  if (line.style==="nil"||line.style==="none") return null;
  const width=Math.min(7,Math.max(1,Number(line.pt)*2||1));
  const dash=line.style==="dotted"?"1 "+width*2:line.style==="dashed"?"8 5":undefined;
  const double=line.style==="double";
  return <g fill="none" stroke={rgb(line)}>
    <path d={paths[side]} strokeWidth={double?width*2+1:width} strokeDasharray={dash}/>
    {double&&<path d={paths[side]} stroke="white" strokeWidth={width}/>}
  </g>;
}

export function DocxBorderDialog({source,side,save,close}:{
  source:BorderSource;side:Side;save:(bytes:Uint8Array)=>void;close:()=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [index,choose]=useState(source.selected?.table??-1);
  const [p,select]=useState({row:source.selected?.row??0,cell:source.selected?.cell??0});
  const [active,focus]=useState(side);
  const [draft,change]=useState<Draft>({});
  const [sync,match]=useState(false);
  const [error,fail]=useState("");
  const table=source.tables[index],edited=Object.keys(draft).length>0;
  const ready=table&&!table.problem;
  const lines=(edge:Side)=>ready?segments(table,p,edge):[];
  const current=lines(active);
  function original(edge:Side) {
    return draft[edge]??(ready?source.line(index,lines(edge)[0].face):blank);
  }
  const line=original(active);
  const style=line.style;
  const hidden=style==="nil"||style==="none";
  function update(patch:Partial<Line>) {
    change({...draft,[active]:{...line,style,...patch}});
    fail("");
  }
  let invalid=table?.problem??"";
  if (ready) {
    try {borderPlan(table,p,draft,sync);} catch(err) {invalid=(err as Error).message;}
  }
  const disabled=!edited||!ready||!!invalid;
  return <dialog ref={dialog} aria-label="셀 테두리" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[35rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (disabled) return;
      try {save(source.createCopy(index,p,draft,sync));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Grid2X2 size={18}/><h2 className="flex-1 text-base font-semibold">셀 테두리</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-5 gap-2">
          <label className="col-span-2 min-w-0">본문 표
            <select aria-label="본문 표" className={field} value={index} disabled={edited} onChange={e=>{
              choose(Number(e.target.value));select({row:0,cell:0});
            }}>
              <option value={-1} disabled>표 선택</option>
              {source.tables.map((t,i)=><option key={i} value={i}>{i+1}. {t.title}</option>)}
            </select>
          </label>
          {ready&&<>
            <label className="min-w-0">행
              <select className={field} aria-label="행" disabled={edited} value={p.row}
                onChange={e=>select({row:Number(e.target.value),cell:0})}>
                {table.rows.map((_,i)=><option key={i} value={i}>{i+1}</option>)}
              </select>
            </label>
            <label className="col-span-2 min-w-0">셀
              <select className={field} aria-label="셀" disabled={edited} value={p.cell}
                onChange={e=>select({...p,cell:Number(e.target.value)})}>
                {table.rows[p.row].cells.map((c,i)=><option key={i} value={i}>{c.column+1}열 {c.text}</option>)}
              </select>
            </label>
          </>}
        </div>
        {ready&&<>
          <div className="grid grid-cols-2 items-center gap-3 rounded-lg bg-slate-50 p-3">
            <svg viewBox="0 0 200 120" role="img" aria-label="셀 테두리 설정 예시" className="w-full">
              <rect x="20" y="16" width="160" height="88" fill="white" stroke="#cbd5e1" strokeDasharray="3 3"/>
              {edges.map(k=><Stroke key={k} side={k} line={original(k)}/>)}
              {edges.map(k=><path key={k} d={paths[k]} stroke="transparent" strokeWidth="14"
                className="cursor-pointer" onClick={()=>focus(k)}/>)}
            </svg>
            <div className="grid grid-cols-2 gap-1.5">
              {edges.map((k,i)=><button key={k} type="button" data-command={"docx."+(421+i)} aria-label={sides[k]}
                aria-pressed={active===k} onClick={()=>focus(k)}
                className={"rounded border py-2 text-xs "+(active===k?"border-blue-700 bg-blue-700 text-white":"border-slate-300 bg-white")}>
                {sides[k]}{draft[k]?" •":""}
              </button>)}
            </div>
          </div>
          <div className="grid grid-cols-2 gap-3">
            <label>선 종류
              <select className={field} aria-label="선 종류" value={style}
                onChange={e=>update({style:e.target.value})}>
                {!Object.hasOwn(styles,style)&&<option disabled value={style}>{style==="none"?"미지정":style}</option>}
                {Object.entries(styles).map(([k,v])=><option key={k} value={k}
                  data-command={k==="double"?"docx.427":k==="dotted"?"docx.428":undefined}>{v}</option>)}
              </select>
            </label>
            <label>굵기 (pt)
              <input className={field} aria-label="굵기" type="number" min="0.25" max="12" step="0.125"
                disabled={hidden} value={line.pt} onChange={e=>update({pt:e.target.value})}/>
            </label>
            <label>선 색
              <select className={field} aria-label="선 색" data-command="docx.429" disabled={hidden}
                value={line.theme||(line.color==="auto"?"auto":"custom")} onChange={e=>{
                  const k=e.target.value;
                  update({theme:source.colors[k]?k:"",color:source.colors[k]??(k==="auto"?"auto":rgb(line).slice(1))});
                }}>
                <option value="auto">자동</option><option value="custom">직접 지정</option>
                {Object.keys(source.colors).map(k=><option key={k} value={k}>강조 {k.slice(-1)} · #{source.colors[k]}</option>)}
              </select>
            </label>
            <label>직접 지정
              <input type="color" aria-label="직접 지정" className="mt-1 block h-9 w-full" disabled={hidden}
                value={rgb(line)} onChange={e=>update({theme:"",color:e.target.value.slice(1).toUpperCase()})}/>
            </label>
          </div>
          <div className="space-y-2 rounded-lg bg-blue-50 p-3 text-xs leading-relaxed text-blue-950" aria-live="polite">
            <strong>{sides[active]} · {describe(line)}</strong>
            {current.map(({face,other,separate},i)=>{
              if (!other) return null;
              const own=draft[active]??source.line(index,face);
              const adjacent=sync&&!separate&&draft[active]||source.line(index,other);
              const win=active==="top"||active==="left"?winner(adjacent,own):winner(own,adjacent);
              return <p key={i}>{other.row+1}행 {table.rows[other.row].cells[other.cell].column+1}열 · {describe(adjacent)}
                {" → "}{separate?"간격이 있어 따로 표시":"표시 예상 · "+describe(win)}</p>;
            })}
            <label className="flex items-center gap-2">
              <input type="checkbox" data-command="docx.430" checked={sync} onChange={e=>match(e.target.checked)}/>
              변경한 변과 맞닿은 인접 셀도 같은 선으로 맞춤
            </label>
          </div>
          <p className="text-xs text-slate-600">점(•)이 있는 선만 사본에 저장됩니다. 표 스타일과 실제 표시 결과는 다를 수 있습니다.</p>
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800 disabled:opacity-50" disabled={!edited}
          onClick={()=>{change({});match(false);fail("");}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={disabled}>테두리 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
