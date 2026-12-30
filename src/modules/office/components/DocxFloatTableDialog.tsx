import {useEffect,useRef,useState,type ReactElement} from "react";
import {Settings2,X} from "lucide-react";
import {defaultPlacement,horizontal,origins,placementChanged,placementPreview,sides,vertical,
  type PageBox,type Placement} from "../adapters/office/docxFloatTable";
import type {FloatSource} from "../adapters/office/docxFloatXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const pair="grid grid-cols-2 gap-3";
function Preview({box,layout}:{box:PageBox;layout:ReturnType<typeof placementPreview>}) {
  const {width,height,left,right,top,bottom,tableWidth,tableHeight}=box;
  const x=layout?.x??left,y=layout?.y??top+(height-top-bottom)*0.25;
  const step=(height-top-bottom)/25;
  const lines:ReactElement[]=[];
  for (let i=0;i<25;i++) {
    const lineY=top+(i+0.5)*step;
    function line(start:number,end:number) {
      if (end-start>width*0.04) lines.push(<line key={i+"-"+start} x1={start} x2={end} y1={lineY} y2={lineY}/>);
    }
    if (lineY<(layout?.top??y)||lineY>(layout?.bottom??y+tableHeight)) line(left,width-right);
    else if (layout) {
      line(left,left+layout.flowLeft);
      line(width-right-layout.flowRight,width-right);
    }
  }
  return <div className="flex items-center gap-4 rounded-lg border border-blue-100 bg-blue-50 p-3">
    <svg role="img" aria-label="표와 본문 배치 예시" viewBox={"0 0 "+width+" "+height}
      className="h-32 w-28 shrink-0 overflow-hidden">
      <rect width={width} height={height} fill="white" stroke="#94a3b8" strokeWidth={width/90}/>
      <g stroke="#b2bed0" strokeWidth={step/3}>{lines}</g>
      <rect x={x} y={y} width={tableWidth} height={tableHeight} fill="#dbeafe" stroke="#1d4ed8" strokeWidth={width/130}/>
      {[1,2].map(n=><path key={n} stroke="#2563eb" strokeWidth={width/200}
        d={"M"+(x+tableWidth*n/3)+" "+y+"v"+tableHeight+"M"+x+" "+(y+tableHeight*n/3)+"h"+tableWidth}/>)}
    </svg>
    <div className="space-y-2 text-xs leading-relaxed text-slate-600">
      <strong className="text-sm text-blue-950">{layout?"본문 감싸기":"본문과 함께 배치"}</strong>
      {layout?<p>표 옆 여유 폭 · 왼쪽 {Math.round(layout.flowLeft/2)/10}pt · 오른쪽 {Math.round(layout.flowRight/2)/10}pt</p>:
        <p>표 앞뒤로 문단이 이어집니다.</p>}
      <p>배치 예시입니다. 문단 위치와 실제 표 높이에 따라 본문 흐름이 달라질 수 있습니다.</p>
      {layout?.clipped&&<p className="text-amber-800">표 일부가 용지를 벗어날 수 있습니다.</p>}
    </div>
  </div>;
}

export function DocxFloatTableDialog({source,close,save}:{
  source:FloatSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [index,choose]=useState(source.selected);
  const table=source.tables[index];
  const [d,change]=useState(table?.placement??defaultPlacement);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const edited=table&&placementChanged(table.placement,d);
  function update(patch:Partial<Placement>) {change({...d,...patch});fail("");}
  let invalid=table?.problem??"",layout;
  if (table&&!invalid) {
    try {layout=placementPreview(table.box,d);} catch(err) {invalid=(err as Error).message;}
  }
  const disabled=!edited||!!invalid;
  function axis(key:"x"|"y") {
    const isX=key==="x",label=isX?"가로":"세로";
    const align=isX?d.xAlign:d.yAlign;
    return <div className="grid grid-cols-3 gap-2">
      <label className="min-w-0">{label} 기준
        <select className={field} aria-label={label+" 기준"} value={isX?d.horizontal:d.vertical}
          onChange={e=>{
            const origin=e.target.value;
            update(isX?{horizontal:origin}:{vertical:origin,yAlign:origin==="text"?"absolute":d.yAlign});
          }}>
          {Object.entries(origins).map(([k,v])=><option key={k} value={k}
            data-command={k==="page"?"docx.416":k==="margin"?"docx.417":"docx.419"}>
            {k==="text"&&!isX?"문단":v}
          </option>)}
        </select>
      </label>
      <label className="min-w-0">{label} 정렬
        <select className={field} aria-label={label+" 정렬"} value={align}
          onChange={e=>update(isX?{xAlign:e.target.value}:{yAlign:e.target.value})}>
          {Object.entries(isX?horizontal:vertical).map(([k,v])=>
            <option key={k} value={k} disabled={!isX&&d.vertical==="text"&&k!=="absolute"}>{v}</option>)}
        </select>
      </label>
      <label className="min-w-0">{label} 위치 (pt)
        <input type="number" step="0.05" className={field} aria-label={label+" 위치"} data-command={isX?"docx.414":"docx.415"}
          disabled={align!=="absolute"} value={align==="absolute"?d[key]:""} onChange={e=>update({[key]:e.target.value})}/>
      </label>
    </div>;
  }
  return <dialog ref={dialog} aria-label="표 배치" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[38rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (disabled) return;
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">표 배치</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-4">
        <div className={pair}>
          <label className="min-w-0">본문 표
            <select aria-label="본문 표" className={field} value={index} disabled={!!edited} onChange={e=>{
              const i=Number(e.target.value);
              choose(i);change(source.tables[i].placement);fail("");
            }}>
              <option value="-1" disabled>표를 선택하세요</option>
              {source.tables.map((t,i)=><option key={i} value={i}>{i+1} · {t.section+1}구역 · {t.label}</option>)}
            </select>
          </label>
          <label className="min-w-0">본문 배치
            <select aria-label="본문 배치" className={field} value={d.floating?"float":"inline"}
              disabled={!table||!!table.problem} onChange={e=>update({floating:e.target.value==="float"})}>
              <option value="inline" data-command="docx.411">인라인 표</option>
              <option value="float" data-command="docx.412">부동 표 · 감싸기</option>
            </select>
          </label>
        </div>
        {!table&&<p>위치를 확인할 표를 선택하세요.</p>}
        {table&&!table.problem&&<>
          {layout!==undefined&&<Preview box={table.box} layout={layout}/>}
          {d.floating&&<>
            {axis("x")}{axis("y")}
            {d.vertical!=="text"&&<p className="text-xs text-amber-800">
              페이지나 여백을 기준으로 놓으면 앞 문단과 겹칠 수 있습니다. 본문을 따라가려면 세로 기준을 문단으로 선택하세요.
            </p>}
            <fieldset data-command="docx.413">
              <legend className="mb-1 font-semibold text-blue-950">본문과의 간격 (pt)</legend>
              <div className="grid grid-cols-4 gap-2" data-command="docx.420">
                {(Object.keys(sides) as (keyof typeof sides)[]).map(k=><label key={k} className="min-w-0">{sides[k]}
                  <input type="number" className={field} aria-label={sides[k]+" 간격"} step="0.05" value={d.gap[k]}
                    onChange={e=>update({gap:{...d.gap,[k]:e.target.value}})}/>
                </label>)}
              </div>
            </fieldset>
            <label className="block min-w-0">앵커 문단
              <select className={field} aria-label="앵커 문단" data-command="docx.419" value={d.anchor}
                disabled={!table.anchors.length} onChange={e=>update({anchor:e.target.value})}>
                <option value="">현재 위치 유지</option>
                {table.anchors.map(a=><option key={a.id} value={a.id}>{Number(a.id)+1} · {a.label}</option>)}
              </select>
            </label>
            <p className="text-xs text-slate-600">{table.anchors.length?
              "문단을 선택하면 같은 구역에서 해당 문단 바로 앞으로 표를 옮깁니다.":"이 구역에 안전하게 이동할 수 있는 문단이 없습니다."}</p>
            <label className="flex items-center gap-2">
              <input type="checkbox" data-command="docx.418" checked={d.avoid}
                onChange={e=>update({avoid:e.target.checked})}/>다른 부동 표와 겹침 방지
            </label>
          </>}
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800 disabled:opacity-50" disabled={!edited}
          onClick={()=>{change(table.placement);fail("");}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={disabled}>표 배치 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
