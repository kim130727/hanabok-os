import {useEffect,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {address,columnName,kinds,operations,type Draft,type Key} from "../adapters/office/docxTableData";
import type {TableDataSource} from "../adapters/office/docxTableDataXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const pair="grid grid-cols-2 gap-3";
function initial(source:TableDataSource,index:number):Draft {
  const t=source.tables[index],p=source.selected?.table===index?source.selected:undefined;
  const col=p?t.rows[p.row]?.cells[p.cell]?.column??0:0;
  const header=source.headers[index]||0;
  return {op:"sort",start:header,end:(t?.rows.length??1)-1,keys:[{column:col,kind:"text",desc:false}],
    source:address(p?.row??0,col),target:address(p?.row??0,col),range:"ABOVE"};
}
export function DocxTableDataDialog({source,close,save}:{
  source:TableDataSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [index,choose]=useState(source.selected?.table??-1);
  const [d,change]=useState(()=>initial(source,index));
  const [error,fail]=useState("");
  const t=source.tables[index],data=source.matrices[index],headers=source.headers[index]||0;
  const sort=d.op==="sort",style=d.op==="style",calc=d.op==="recalc";
  function update(patch:Partial<Draft>) {change({...d,...patch});fail("");}
  function keyAt(i:number,patch:Partial<Key>) {
    update({keys:d.keys.map((k,j)=>i===j?{...k,...patch}:k)});
  }
  let invalid="",preview:ReturnType<typeof source.plan>|undefined;
  try {preview=source.plan(index,d);} catch(err) {invalid=(err as Error).message;}
  function cellInput(k:"target"|"source") {
    const title=k==="source"?"원본 셀":"대상 셀";
    return <label>{title}
      <input className={field} aria-label={title} placeholder="B5" value={d[k]} onChange={e=>update({[k]:e.target.value.toUpperCase()})}/>
    </label>;
  }
  return <dialog ref={dialog} aria-label="표 데이터" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[37rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!preview) return;
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">표 데이터</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-4">
        <div className={pair}>
          <label className="min-w-0">본문 표
            <select aria-label="본문 표" className={field} value={index} onChange={e=>{
              const i=Number(e.target.value);
              choose(i);change(initial(source,i));fail("");
            }}>
              <option disabled value={-1}>표 선택</option>
              {source.tables.map((item,i)=><option key={i} value={i}>{i+1}. {item.title}</option>)}
            </select>
          </label>
          <label>작업
            <select aria-label="작업" className={field} value={d.op} onChange={e=>update({op:e.target.value as Draft["op"]})}>
              {Object.entries(operations).map(([k,v],i)=><option key={k} value={k}
                data-command={"docx."+[451,456,457,458,460][i]}>{v}</option>)}
            </select>
          </label>
        </div>
        {t&&!t.problem&&<>
          {sort?<>
            <div className="grid grid-cols-3 items-end gap-2">
              {(["start","end"] as const).map(k=>{
                const title=k==="start"?"시작 행":"끝 행";
                return <label key={k}>{title}
                  <select aria-label={title} className={field} value={d[k]} onChange={e=>update({[k]:Number(e.target.value)})}>
                    {data.map((_,i)=><option key={i} value={i} disabled={i<headers}>{i+1}행</option>)}
                  </select>
                </label>;
              })}
              <label className="flex items-center gap-1 pb-2 text-xs">
                <input type="checkbox" data-command="docx.455" disabled={headers>0} checked={d.start>0}
                  onChange={e=>update({start:e.target.checked?1:0})}/>머리글 제외
              </label>
            </div>
            <div className="space-y-2 rounded-lg bg-slate-50 p-3">
              {d.keys.map((key,i)=>{
                const n=i+1;
                return <div key={i} className="grid grid-cols-3 gap-2">
                  <label className="min-w-0">기준 {n}
                    <select className={field} aria-label={"기준 열 "+n} value={key.column} onChange={e=>keyAt(i,{column:Number(e.target.value)})}>
                      {data[0].map((cell,j)=><option key={j} value={j}>{columnName(j)} · {cell.text.slice(0,26)}</option>)}
                    </select>
                  </label>
                  <label>유형
                    <select className={field} aria-label={"유형 "+n} value={key.kind} onChange={e=>keyAt(i,{kind:e.target.value as Key["kind"]})}>
                      {Object.entries(kinds).map(([k,v],j)=><option key={k} value={k} data-command={"docx."+(451+j)}>{v}</option>)}
                    </select>
                  </label>
                  <label>순서
                    <select className={field} aria-label={"순서 "+n} value={key.desc?"desc":"asc"} onChange={e=>keyAt(i,{desc:e.target.value==="desc"})}>
                      <option value="asc">오름차순</option><option value="desc">내림차순</option>
                    </select>
                  </label>
                </div>;
              })}
              <div className="flex gap-4 text-xs text-blue-800">
                <button type="button" data-command="docx.454" className="disabled:text-slate-400" disabled={d.keys.length>=Math.min(3,t.grid.length)}
                  onClick={()=>update({keys:[...d.keys,{kind:"text",desc:false,column:t.grid.findIndex((_,j)=>!d.keys.some(k=>k.column===j))}]})}>+ 기준 추가</button>
                {d.keys.length>1&&<button type="button" onClick={()=>update({keys:d.keys.slice(0,-1)})}>마지막 기준 삭제</button>}
              </div>
            </div>
            <p className="text-xs text-slate-600" data-command="docx.459">병합 셀이나 수식이 있는 행은 범위에서 제외하세요. 빈 칸은 뒤로 보냅니다.</p>
          </>:<>
            <div className="max-h-36 overflow-auto rounded-lg border border-slate-200">
              <table className="w-full border-collapse text-xs" aria-label="원본 셀 주소">
                <thead className="sticky top-0 bg-slate-100"><tr><th/>{t.grid.map((_,j)=><th key={j} className="py-1">{columnName(j)}</th>)}</tr></thead>
                <tbody>{data.map((row,i)=><tr key={i}>
                  <th className="bg-slate-100 px-2">{i+1}</th>
                  {row.map((c,j)=>{
                    const id=address(i,j);
                    return <td key={id} className="border border-slate-200">
                      <button type="button" aria-label={id} disabled={calc||c.merged} aria-pressed={d.target===id&&!calc}
                        className={"block w-full min-w-16 max-w-44 truncate px-2 py-1.5 "+(c.merged?"bg-slate-100 text-slate-500":
                          !calc&&id===d.target?"bg-blue-700 text-white":style&&id===d.source?"bg-blue-100":"")}
                        onClick={()=>update({target:id})}>{c.text||(c.merged?"병합":" ")}</button>
                    </td>;
                  })}
                </tr>)}</tbody>
              </table>
            </div>
            {!calc&&<div className={pair}>
              {style?cellInput("source"):cellInput("target")}
              {style?cellInput("target"):<label>계산 범위
                <input className={field} aria-label="계산 범위" placeholder="B2:B5" value={d.range} onChange={e=>update({range:e.target.value.toUpperCase()})}/>
              </label>}
            </div>}
            <p className="text-xs leading-relaxed text-slate-600">{calc?"이 표에서 지원하는 SUM과 AVERAGE 수식의 결과를 갱신합니다.":
              style?"원본 주소를 입력하고 표에서 대상 셀을 선택하세요.":"빈 칸이나 수식 셀을 선택하세요. B2:B5 또는 ABOVE, BELOW, LEFT, RIGHT를 입력하면 숫자만 계산합니다."}</p>
          </>}
          {preview&&<div className="space-y-2 rounded-lg bg-blue-50 p-3 text-blue-950" aria-live="polite">
            <strong>{preview.summary}</strong>
            <div className="max-h-32 space-y-1 overflow-auto text-xs leading-relaxed">
              {preview.lines.map((s,i)=><p key={i} className="break-words">{s}</p>)}
            </div>
          </div>}
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!preview} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">
          데이터 사본 저장
        </button>
      </footer>
    </form>
  </dialog>;
}
