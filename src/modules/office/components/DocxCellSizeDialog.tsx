import {useEffect,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {emptySize,heights,sizeEdited,sizePlan,widths,type Cell,type Measure,type SizeDraft} from "../adapters/office/docxCellSize";
import type {CellSizeSource} from "../adapters/office/docxCellXml";

const input="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const pair="grid grid-cols-2 gap-3";
const columns=(c:Cell)=>c.span===1?(c.column+1)+"열":(c.column+1)+"~"+(c.column+c.span)+"열";
function describe(m:Measure) {
  if (m.type==="auto") return "자동";
  if (m.type==="pct") return m.value+"%";
  if (m.type==="dxa") return m.value+"pt";
  if (m.type==="exact"||m.type==="atLeast") return heights[m.type].split(" ")[0]+" "+m.value+"pt";
  return "미지정";
}

export function DocxCellSizeDialog({source,close,save}:{
  source:CellSizeSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [index,choose]=useState(source.selected?.table??-1);
  const [row,pickRow]=useState(source.selected?.row??0);
  const [cell,pickCell]=useState(source.selected?.cell??0);
  const [d,change]=useState<SizeDraft>(emptySize);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const table=source.tables[index],current=table?.rows[row],item=current?.cells[cell];
  const width=item&&d.cells[item.key],height=d.rows[row];
  const edited=sizeEdited(d);
  let invalid="",plan;
  if (table) {
    try {plan=sizePlan(table,d);} catch(err) {invalid=(err as Error).message;}
  }
  function update(patch:Partial<SizeDraft>) {change({...d,...patch});fail("");}
  function setWidth(type:string,value:string) {
    const cells={...d.cells};
    if (type) cells[item.key]={type,value};else delete cells[item.key];
    update({cells});
  }
  function setHeight(type:string,value:string) {
    const rows={...d.rows};
    if (type) rows[row]={type,value};else delete rows[row];
    update({rows});
  }
  const disabled=!item||!edited||!!invalid;
  return <dialog ref={dialog} aria-label="표 셀 크기" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[38rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (disabled) return;
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">표 셀 크기</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className={pair}>
          <label className="min-w-0">본문 표
            <select aria-label="본문 표" className={input} value={index} disabled={edited} onChange={e=>{
              choose(Number(e.target.value));pickRow(0);pickCell(0);fail("");
            }}>
              <option value="-1" disabled>표를 선택하세요</option>
              {source.tables.map((t,i)=><option key={i} value={i}>{i+1} · {t.title}</option>)}
            </select>
          </label>
          <label className="min-w-0">대상 행
            <select aria-label="대상 행" className={input} value={row} disabled={!current}
              onChange={e=>{pickRow(Number(e.target.value));pickCell(0);}}>
              {table?.rows.map((r,i)=><option key={i} value={i}>{i+1}행 · {r.cells[0].text||"빈 셀"}</option>)}
            </select>
          </label>
        </div>
        {!table&&<p className="text-slate-600">선택한 셀을 구분하기 어렵습니다. 표와 행을 고른 뒤 아래에서 셀을 선택하세요.</p>}
        {item&&<>
          <section className="space-y-3 rounded-lg border border-blue-100 bg-blue-50 p-3">
            <div className="flex flex-wrap items-center justify-between gap-1 text-blue-950">
              <strong>{row+1}행 · {columns(item)}</strong>
              <span className="text-xs">표 기준 폭 {table.preferred/20}pt · {table.grid.length}열</span>
            </div>
            <div className="flex gap-1 overflow-x-auto" aria-label="대상 셀" data-command="docx.401">
              {current.cells.map((c,i)=><button type="button" key={c.column} onClick={()=>pickCell(i)}
                aria-pressed={i===cell} aria-label={columns(c)+" "+(c.text||"빈 셀")}
                style={{flex:c.span+" 0 0%"}} className="min-w-24 rounded border border-blue-200 bg-white p-2 text-left aria-pressed:border-blue-700 aria-pressed:bg-blue-700 aria-pressed:text-white">
                <span className="block truncate font-semibold">{c.text||"빈 셀"}</span>
                <span className="block text-xs">{columns(c)} · {describe(d.cells[c.key]??c.width)}</span>
              </button>)}
            </div>
            <div className={pair}>
              <label className="min-w-0">셀 폭 방식
                <select className={input} aria-label="셀 폭 방식" value={width?.type??""} onChange={e=>{
                  const t=e.target.value;
                  const estimate=table.grid.slice(item.column,item.column+item.span).reduce((a,b)=>a+b,0);
                  setWidth(t,item.width.type===t?item.width.value:t==="pct"?String(Math.round(5000*item.span/table.grid.length)/50):String(estimate/20));
                }}>
                  <option value="">원본 · {describe(item.width)}</option>
                  {Object.entries(widths).map(([k,v])=><option key={k} value={k}
                    data-command={k==="pct"?"docx.402":k==="dxa"?"docx.403":"docx.404"}>{v}</option>)}
                </select>
              </label>
              <label className="min-w-0">셀 폭 {(width??item.width).type==="pct"?"(%)":"(pt)"}
                <input type="number" className={input} aria-label="셀 폭" disabled={!width||width.type==="auto"}
                  step={width?.type==="pct"?0.02:0.05} placeholder={!width?item.width.value:""} value={width&&width.type!=="auto"?width.value:""}
                  onChange={e=>setWidth(width.type,e.target.value)}/>
              </label>
            </div>
            <p className="text-xs text-slate-600">다른 셀로 이동해도 입력은 유지됩니다. 세로 병합 셀은 연결된 행에 같은 폭을 적용합니다.</p>
          </section>
          <div className={pair}>
            <label className="min-w-0">행 높이 방식
              <select className={input} aria-label="행 높이 방식" value={height?.type??""}
                onChange={e=>setHeight(e.target.value,Number(current.height.value)>0?current.height.value:"18")}>
                <option value="">원본 · {describe(current.height)}</option>
                {Object.entries(heights).map(([k,v])=><option key={k} value={k}
                  data-command={k==="auto"?"docx.406":k==="atLeast"?"docx.407":"docx.408"}>{v}</option>)}
              </select>
            </label>
            <label>행 높이 (pt)
              <input type="number" className={input} aria-label="행 높이" step="0.05" disabled={!height||height.type==="auto"}
                placeholder={!height&&current.height.type&&current.height.type!=="auto"?current.height.value:""} value={height&&height.type!=="auto"?height.value:""} onChange={e=>setHeight(height.type,e.target.value)}/>
            </label>
          </div>
          <section className="space-y-3 border-t border-slate-200 pt-3">
            <h3 className="font-semibold text-blue-950">표 전체 설정</h3>
            <div className={pair}>
              <label>기본 셀 간격 (pt)
                <input type="number" className={input} aria-label="기본 셀 간격" data-command="docx.409" step="0.05"
                  value={d.gap} placeholder={"원본 "+table.gap/20} onChange={e=>update({gap:e.target.value})}/>
              </label>
              <label>들여쓰기 (pt)
                <input type="number" className={input} aria-label="들여쓰기" data-command="docx.410" step="0.05"
                  value={d.indent} placeholder={"원본 "+table.indent/20} onChange={e=>update({indent:e.target.value})}/>
              </label>
            </div>
            <label className="block">폭 초과 처리
              <select className={input} aria-label="폭 초과 처리" data-command="docx.405" value={d.policy}
                onChange={e=>update({policy:e.target.value})}>
                <option value="">초과 시 저장 차단 · 원본 {table.layout==="fixed"?"고정":table.layout==="autofit"?"자동 맞춤":"배치"} 유지</option>
                <option value="autofit">내용에 따라 자동 맞춤</option>
                <option value="fixed">고정 배치 · 초과 시 저장 차단</option>
              </select>
            </label>
            {plan&&<p className="text-xs text-slate-600">사용 가능 폭 {plan.limit/20}pt
              {plan.overflow.length>0?" · 초과한 "+plan.overflow.length+"개 행은 편집기에서 폭을 조정할 수 있습니다.":""}</p>}
          </section>
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800 disabled:opacity-50" disabled={!edited}
          onClick={()=>{change(emptySize);fail("");}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={disabled}>표 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
