import {useEffect,useRef,useState} from "react";
import {LayoutGrid,X} from "lucide-react";
import {changed,labels,layout,palettes,regions,type Design,type Region} from "../adapters/office/docxTableStyle";
import type {TableStyleSource} from "../adapters/office/docxTableStyleXml";

const field="mt-1 block w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const groups:Region[][]=[["firstCol","lastCol"],["firstRow","lastRow"],["band1Horz","band2Horz"],
  ["band1Vert","band2Vert"],["nwCell","seCell"]];
function ink(fill:string) {
  const n=parseInt(fill,16);
  return (n>>16)*299+((n>>8)&255)*587+(n&255)*114>145000?"#0f172a":"white";
}

export function DocxTableStyleDialog({source,close,save}:{
  source:TableStyleSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [index,choose]=useState(source.selected);
  const [d,change]=useState<Design>(source.designs[index]??{fills:{},rows:"1",cols:"1"});
  const [error,fail]=useState("");
  const table=source.tables[index],ready=table&&!table.problem;
  const edited=ready&&changed(source.designs[index],d);
  let invalid=table?.problem??"",preview:ReturnType<typeof layout>=[];
  if (ready) {
    try {preview=layout(table,d);} catch(err) {invalid=(err as Error).message;}
  }
  function update(patch:Partial<Design>) {
    change({...d,...patch});fail("");
  }
  function fill(k:Region,color?:string) {
    const fills={...d.fills};
    if (color) fills[k]=color;
    else delete fills[k];
    update({fills});
  }
  const disabled=!edited||!!invalid;
  return <dialog ref={dialog} aria-label="조건부 표 스타일" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[37rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (disabled) return;
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <LayoutGrid size={18}/><h2 className="flex-1 text-base font-semibold">조건부 표 스타일</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-3">
        <div className="grid grid-cols-4 gap-2">
          <label className="col-span-2 min-w-0">본문 표
            <select className={field} aria-label="본문 표" value={index} disabled={edited} onChange={e=>{
              const i=Number(e.target.value);
              choose(i);change(source.designs[i]);fail("");
            }}>
              <option value={-1} disabled>표 선택</option>
              {source.tables.map((t,i)=><option key={i} value={i}>{i+1}. {t.title}</option>)}
            </select>
          </label>
          {ready&&(["rows","cols"] as const).map(k=>{
            const title=k==="rows"?"행 밴드":"열 밴드";
            return <label key={k} className="min-w-0">{title}
              <input type="number" min="0" max="3" step="1" className={field} aria-label={title}
                data-command="docx.440" value={d[k]} onChange={e=>update({[k]:e.target.value})}/>
            </label>;
          })}
        </div>
        {ready&&<>
          <div className="grid grid-cols-3 gap-2" role="group" aria-label="색 조합">
            {palettes.map(({name,colors})=>{
              const selected=regions.every((k,i)=>d.fills[k]===colors[i]);
              return <button key={name} type="button" aria-pressed={selected} onClick={()=>
                update({fills:Object.fromEntries(regions.map((k,i)=>[k,colors[i]]))})}
                className={"flex items-center justify-center gap-2 rounded-lg border p-2 text-xs "+
                  (selected?"border-blue-600 bg-blue-50 text-blue-900":"border-slate-300 bg-white")}>
                <span className="grid grid-cols-3 overflow-hidden rounded-sm" aria-hidden="true">
                  {[7,9,9,0,3,1,0,2,8].map((n,i)=><span key={i} className="h-2 w-3" style={{backgroundColor:"#"+colors[n]}}/>)}
                </span>{name}
              </button>;
            })}
          </div>
          <div className="max-h-36 overflow-auto rounded-lg border border-slate-200 bg-slate-50 p-2">
            {preview.length>0?<table aria-label="표 스타일 미리보기" className="w-full table-fixed border-collapse bg-white text-xs">
              <tbody>{preview.slice(0,12).map((row,i)=><tr key={i}>
                {table.rows[i].cells[0].column>0&&<td colSpan={table.rows[i].cells[0].column}/>}
                {row.map(({rowSpan,region,fill},j)=>{
                  if (!rowSpan) return null;
                  const cell=table.rows[i].cells[j],direct=source.direct[index][i][j];
                  const color=direct??fill??"FFFFFF";
                  return <td key={j} rowSpan={rowSpan} colSpan={cell.span}
                    title={direct?"직접 지정":region?labels[region]:"기본"} className="truncate border border-slate-300 px-2 py-1.5"
                    style={{backgroundColor:"#"+color,color:ink(color)}}>{cell.text||" "}</td>;
                })}
              </tr>)}</tbody>
            </table>:<p>밴드 크기를 확인하세요.</p>}
            {table.rows.length>12&&<p className="text-xs">처음 12개 행을 표시합니다.</p>}
          </div>
          <div className="grid grid-cols-2 gap-x-4 gap-y-1" role="group" aria-label="강조 위치">
            {groups.flat().map(k=>{
              const i=regions.indexOf(k),color=d.fills[k],fallback=palettes[0].colors[i];
              return <div key={k} className="flex items-center gap-2 border-b border-slate-100 py-1">
                <label className="flex flex-1 items-center gap-2">
                  <input type="checkbox" checked={!!color} data-command={k==="firstRow"?undefined:"docx."+(431+i)}
                    onChange={e=>fill(k,e.target.checked?fallback:undefined)}/>{labels[k]}
                </label>
                <input type="color" aria-label={labels[k]+" 색"} value={"#"+(color??fallback)}
                  className={"h-6 w-8 cursor-pointer "+(color?"":"opacity-40")}
                  onChange={e=>fill(k,e.target.value.slice(1).toUpperCase())}/>
              </div>;
            })}
          </div>
          <p className="text-xs leading-relaxed text-slate-600">
            밴드는 1~3개씩 반복하며 0이면 꺼집니다. 모서리를 켜면 해당 행과 열이 밴드에서 제외됩니다.
            직접 지정한 셀 배경은 유지됩니다.
          </p>
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800 disabled:opacity-50" disabled={!edited}
          onClick={()=>{change(source.designs[index]);fail("");}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={disabled}>스타일 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
