import {useEffect,useRef,useState} from "react";
import {LayoutGrid,X} from "lucide-react";
import {alignments,changed,initial,insertPoint,keys,kinds,margins,sides,validate,validateBox,
  type Box,type Point,type Shape} from "../adapters/office/docxFloatingShape";
import type {ShapeSource} from "../adapters/office/docxFloatingShapeXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const state=(active:boolean)=>"rounded-md border py-2 text-xs "+(active?
  "border-blue-600 bg-blue-50 font-semibold text-blue-900":"border-slate-300 bg-white");
const dimensions={w:"너비",h:"높이",x:"가로 위치",y:"세로 위치"};

function Preview({shape,index,pick,move,existing}:{
  shape:Shape;index:number;pick:(i:number)=>void;move:(i:number,p:Point)=>void;existing:boolean;
}) {
  const drag=useRef<number|null>(null);
  const {kind,points,closed,box,label}=shape;
  const size=(v:string)=>Number.isFinite(Number(v))?Math.min(169094,Math.max(0,Number(v))):0;
  const w=size(shape.w),h=size(shape.h);
  const scale=Math.min(w?248/w:248,h?124/h:248);
  const width=w*scale,height=h*scale;
  const x0=(284-width)/2,y0=(160-height)/2;
  const free=kind==="freeform",line=kind==="line";
  const path=free?points.map((p,i)=>(i?"L":"M")+(p.x||0)+" "+(p.y||0)).join(" ")+(closed?" Z":""):
    kinds[kind][2];
  const {lIns,rIns,tIns,bIns}=box.inset;
  const tx=x0+size(lIns)*scale,ty=y0+size(tIns)*scale;
  const tw=width-(size(lIns)+size(rIns))*scale,th=height-(size(tIns)+size(bIns))*scale;
  const rect=existing||(!line&&label.length>0);
  return <svg className="block w-full touch-none rounded-lg bg-slate-50" style={{height:164}}
    viewBox="0 0 284 160" aria-label="도형 미리보기" role="img"
    onPointerMove={e=>{
      const i=drag.current,svg=e.currentTarget,m=svg.getScreenCTM();
      if (i===null||!m||!width||!height) return;
      const p=new DOMPoint(e.clientX,e.clientY).matrixTransform(m.inverse());
      const limit=(n:number)=>Math.min(100,Math.max(0,Math.round(n*100)));
      move(i,{x:limit((p.x-x0)/width),y:limit((p.y-y0)/height)});
    }} onLostPointerCapture={()=>{drag.current=null;}}>
    {line?<line x1={x0} y1={shape.flip?y0+height:y0} x2={x0+width} y2={shape.flip?y0:y0+height}
        stroke="#1d4ed8" strokeWidth="2"/>:
      <path d={existing?"M0 0H100V100H0Z":path} transform={`translate(${x0} ${y0}) scale(${width/100} ${height/100})`}
        fill={free&&!closed?"none":"#dbeafe"} stroke="#1d4ed8" strokeWidth="2" vectorEffect="non-scaling-stroke"/>}
    {rect&&tw>0&&th>0&&<>
      <rect x={tx} y={ty} width={tw} height={th} stroke="#6481a1" strokeDasharray="4 3" fill="none"/>
      <foreignObject x={tx} y={ty} width={tw} height={th}>
        <div className="flex h-full flex-col overflow-hidden whitespace-pre-wrap break-words text-xs text-blue-950"
          style={{justifyContent:box.align==="ctr"?"center":box.align==="b"?"end":"start"}}>{label||"본문"}</div>
      </foreignObject>
    </>}
    {free&&points.map((p,i)=><circle key={i} cx={x0+width*(p.x||0)/100} cy={y0+height*(p.y||0)/100}
      r={i===index?6:5} fill={i===index?"#1d4ed8":"white"} stroke="#1d4ed8" strokeWidth="2" className="cursor-move"
      onPointerDown={e=>{e.currentTarget.ownerSVGElement!.setPointerCapture(e.pointerId);drag.current=i;pick(i);}}/>)}
  </svg>;
}

export function DocxShapeGallery({source,close,save}:{
  source:ShapeSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=ref.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [target,select]=useState(-1);
  const existing=source.boxes[target];
  const [paragraph,setParagraph]=useState(source.selected);
  const [d,setDraft]=useState(initial);
  const [index,pick]=useState(0);
  const [error,fail]=useState("");
  const point=d.points[index];
  function update(patch:Partial<Shape>) {setDraft({...d,...patch});fail("");}
  function move(i:number,p:Point) {update({points:d.points.map((old,j)=>i===j?p:old)});}
  function editBox(patch:Partial<Box>) {update({box:{...d.box,...patch}});}
  let invalid=existing?.issue??"",enabled=false;
  if (!invalid) {
    try {
      if (existing) {
        validateBox(d.box,existing.w,existing.h);
        enabled=changed(existing.initial,d.box);
      } else {validate(d);enabled=true;}
    } catch(err) {invalid=(err as Error).message;}
  }
  return <dialog ref={ref} aria-label="부동 도형" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[36rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!enabled) return;
      try {save(existing?source.edit(target,d.box):source.create(paragraph,d));}
      catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <LayoutGrid size={18}/><h2 className="flex-1 text-base font-semibold">부동 도형</h2>
        <button type="button" aria-label="도형 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-4 py-3">
        {source.boxes.length>0&&<label className="block text-xs">편집 대상
          <select aria-label="편집 대상" value={target} className={field} onChange={e=>{
            const i=Number(e.target.value),info=source.boxes[i];
            select(i);pick(0);fail("");
            setDraft(info?{...initial,w:String(info.w/12700),h:String(info.h/12700),label:info.label,box:info.initial}:initial);
          }}>
            <option value={-1}>새 도형 삽입</option>
            {source.boxes.map((item,i)=><option key={i} value={i}>{i+1}. {item.name} {item.link}</option>)}
          </select>
        </label>}
        {!existing&&<>
          <div role="group" aria-label="도형 종류" className="grid gap-1.5"
            style={{gridTemplateColumns:"repeat(auto-fit,minmax(68px,1fr))"}}>
            {keys.map(k=><button type="button" key={k} data-command={kinds[k][1]} aria-pressed={d.kind===k}
              className={state(d.kind===k)} onClick={()=>update({kind:k})}>
              <svg viewBox="-6 -6 112 112" className="mx-auto mb-1 h-7 w-9" aria-hidden="true">
                <path d={kinds[k][2]} fill="#dbeafe" stroke="#1d4ed8" strokeWidth="6" strokeLinejoin="round"/>
              </svg>{kinds[k][0]}
            </button>)}
          </div>
          <label className="block text-xs">기준 문단
            <select aria-label="기준 문단" className={field} value={paragraph} onChange={e=>setParagraph(Number(e.target.value))}>
              {source.paragraphs.map((name,i)=><option key={i} value={i}>{name}</option>)}
              <option value={source.paragraphs.length}>문서 끝에 새 문단</option>
            </select>
          </label>
        </>}
        {!existing?.issue&&<>
          <Preview shape={d} index={index} pick={pick} move={move} existing={!!existing}/>
          {existing?<p className="text-xs text-slate-600">{existing.link&&existing.link+" · "}여백과 정렬 예시입니다. 본문과 연결 순서는 유지합니다.</p>:<>
            {d.kind==="freeform"&&<div className="space-y-2 rounded-lg bg-blue-50 p-3 text-xs text-blue-950">
              <div className="grid grid-cols-3 gap-2">
                <label>경로점
                  <select aria-label="경로점" className={field} value={index} onChange={e=>pick(Number(e.target.value))}>
                    {d.points.map((_,i)=><option key={i} value={i}>{i+1}번</option>)}
                  </select>
                </label>
                {(["x","y"] as const).map(key=><label key={key}>{key==="x"?"가로":"세로"} (%)
                  <input type="number" min="0" max="100" aria-label={"점 "+key} className={field} value={Number.isFinite(point[key])?point[key]:""}
                    onChange={e=>move(index,{...point,[key]:e.target.valueAsNumber})}/>
                </label>)}
              </div>
              <div className="flex gap-3 text-blue-800">
                <button type="button" disabled={d.points.length>=128}
                  onClick={()=>{update({points:insertPoint(d.points,index)});pick(index+1);}}>+ 점 추가</button>
                <button type="button" disabled={d.points.length<=(d.closed?3:2)} className="disabled:opacity-40"
                  onClick={()=>{update({points:d.points.filter((_,i)=>i!==index)});pick(Math.max(0,index-1));}}>점 삭제</button>
                <label className="ml-auto flex items-center gap-1"><input type="checkbox" checked={d.closed}
                  onChange={e=>update({closed:e.target.checked})}/>경로 닫기</label>
              </div>
              <p>점을 끌거나 왼쪽 위 기준으로 좌표를 입력하세요.</p>
            </div>}
            <div className="grid grid-cols-2 gap-2 min-[520px]:grid-cols-4">
              {(Object.keys(dimensions) as (keyof typeof dimensions)[]).map(key=><label key={key} className="min-w-0 text-xs">
                {dimensions[key]} (pt)
                <input type="number" step="any" aria-label={dimensions[key]} value={d[key]} className={field}
                  onChange={e=>update({[key]:e.target.value})}/>
              </label>)}
            </div>
            <p className="text-xs text-slate-600">가로는 열, 세로는 문단 기준입니다. 사각형으로 본문을 감쌉니다.</p>
            {d.kind==="line"?<label className="flex items-center gap-2">
              <input type="checkbox" checked={d.flip} onChange={e=>update({flip:e.target.checked})}/>직선 기울기 반전
            </label>:<label className="block text-xs">도형 안 텍스트
              <textarea rows={2} maxLength={2000} aria-label="도형 안 텍스트" className={field} value={d.label}
                onChange={e=>update({label:e.target.value})}/>
            </label>}
          </>}
          {(existing||d.kind!=="line"&&d.label)&&<>
            <div role="group" aria-label="수직 정렬" data-command="docx.509" className="grid grid-cols-3 gap-2">
              {(Object.keys(alignments) as Box["align"][]).map(k=><button type="button" key={k}
                aria-pressed={d.box.align===k} className={state(d.box.align===k)} onClick={()=>editBox({align:k})}>{alignments[k]}</button>)}
            </div>
            <div className="grid grid-cols-2 gap-2 min-[520px]:grid-cols-4" data-command="docx.510">
              {sides.map(k=><label className="min-w-0 text-xs" key={k}>{margins[k]} 여백 (pt)
                <input type="number" step="any" min="0" className={field} aria-label={margins[k]+" 여백"}
                  value={d.box.inset[k]} onChange={e=>editBox({inset:{...d.box.inset,[k]:e.target.value}})}/>
              </label>)}
            </div>
          </>}
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-4 py-2 text-red-700">{invalid||error}</p>}
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!enabled} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">도형 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
