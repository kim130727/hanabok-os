import {useEffect,useRef,useState} from "react";
import {WrapText,X} from "lucide-react";
import {changed,contour,gaps,insertPoint,intervals,keys,modes,rectangle,sides,size,validate,
  type Draft,type Mode,type Point,type Side} from "../adapters/office/docxPictureWrap";
import type {PictureSource} from "../adapters/office/docxPictureWrapXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const pair="grid grid-cols-2 gap-3";
const baseNames:Record<string,string>={column:"열",paragraph:"문단",page:"페이지",margin:"여백",character:"문자",line:"줄"};
const blank:Draft={mode:"wrapSquare",side:"bothSides",gap:{distT:"0",distB:"0",distL:"0",distR:"0"},points:rectangle};
function Preview({d,url,ratio,index,pick,move}:{
  d:Draft;url:string;ratio:number;index:number;pick:(i:number)=>void;move:(i:number,p:Point)=>void;
}) {
  const drag=useRef<number|null>(null);
  const w=Math.min(174,114*ratio),h=w/ratio,x=190-w/2,y=84-h/2;
  const gap=(n:string)=>Math.min(50,Math.max(0,Number(n)||0));
  const left=x-gap(d.gap.distL),right=x+w+gap(d.gap.distR);
  const top=y-gap(d.gap.distT),bottom=y+h+gap(d.gap.distB);
  const points=d.points.slice(0,256).map(p=>({x:x+w*(p.x||0)/size,y:y+h*(p.y||0)/size}));
  const editable=contour(d.mode)&&d.points.length<=256;
  return <svg viewBox="0 0 440 168" aria-label="그림과 본문 흐름 예시" className="block w-full rounded-lg bg-slate-50"
    onPointerMove={e=>{
      if (drag.current===null) return;
      const matrix=e.currentTarget.getScreenCTM();
      if (!matrix) return;
      const p=new DOMPoint(e.clientX,e.clientY).matrixTransform(matrix.inverse());
      const unit=(v:number)=>Math.round(size*Math.max(0,Math.min(1,v)));
      move(drag.current,{x:unit((p.x-x)/w),y:unit((p.y-y)/h)});
    }}
    onPointerUp={()=>drag.current=null} onPointerCancel={()=>drag.current=null} onLostPointerCapture={()=>drag.current=null}>
    <rect x={x} y={y} width={w} height={h} fill="#dbeafe" stroke="#93c5fd"/>
    {url&&<image href={url} x={x} y={y} width={w} height={h} preserveAspectRatio="none"/>}
    <g stroke="#94a3b8" strokeWidth={3} strokeLinecap="round">
      {Array.from({length:15},(_,i)=>{
        const line=14+i*10;
        const spans=line<top||line>bottom||d.points.length>256?[[0,440]]:intervals(d,(line-top)*size/(bottom-top),440,left,right);
        return spans.map(([a,b],j)=>b-a>20&&<line key={i+"-"+j} x1={Math.max(12,a+6)} x2={Math.min(428,b-6)} y1={line} y2={line}/>);
      })}
    </g>
    {editable&&<>
      <polygon points={points.map(p=>p.x+","+p.y).join(" ")} fill="#2563eb" fillOpacity=".08" stroke="#1d4ed8" strokeWidth={1.6}/>
      {points.map((p,i)=><circle key={i} cx={p.x} cy={p.y} r={i===index?6:5} fill={i===index?"#1d4ed8":"white"}
        stroke="#1d4ed8" strokeWidth={2} style={{touchAction:"none",cursor:"grab"}}
        onPointerDown={e=>{e.currentTarget.setPointerCapture(e.pointerId);drag.current=i;pick(i);}}/>)}
    </>}
  </svg>;
}

export function DocxPictureWrapDialog({source,mode,save,close}:{
  source:PictureSource;mode?:Mode;save:(bytes:Uint8Array)=>void;close:()=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  function initial(i:number) {
    const d=source.pictures[i]?.initial??blank;
    return mode?{...d,mode}:d;
  }
  const [index,choose]=useState(source.selected);
  const [d,change]=useState(()=>initial(index));
  const [point,pick]=useState(0);
  const [error,fail]=useState("");
  const [url,setUrl]=useState("");
  useEffect(()=>{
    const image=source.preview(index);
    const href=image?URL.createObjectURL(image):"";
    setUrl(href);
    return ()=>{if (href) URL.revokeObjectURL(href);};
  },[index,source]);
  const picture=source.pictures[index],p=d.points[point],vertical=d.mode==="wrapTopAndBottom";
  function update(patch:Partial<Draft>) {change({...d,...patch});fail("");}
  function move(i:number,v:Point) {update({points:d.points.map((old,j)=>i===j?v:old)});}
  let invalid=picture?.problem??"",enabled=false;
  if (picture&&!invalid) {
    try {
      validate(d);
      enabled=picture.unwrapped||changed(picture.initial,d);
    } catch(err) {invalid=(err as Error).message;}
  }
  return <dialog ref={dialog} aria-label="그림 감싸기" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[35rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!enabled) return;
      try {save(source.createCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <WrapText size={18}/><h2 className="flex-1 text-base font-semibold">그림 감싸기</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-3">
        <div className={pair}>
          <label className="min-w-0">본문 그림
            <select className={field} aria-label="본문 그림" value={index} onChange={e=>{
              const i=Number(e.target.value);
              choose(i);change(initial(i));pick(0);fail("");
            }}>
              <option value={-1} disabled>그림 선택</option>
              {source.pictures.map((item,i)=><option key={i} value={i}>{i+1}. {item.label}</option>)}
            </select>
          </label>
          {picture&&<label>감싸기 방식
            <select className={field} aria-label="감싸기 방식" value={d.mode} onChange={e=>update({mode:e.target.value as Mode})}>
              {Object.entries(modes).map(([k,v])=><option key={k} value={k}
                data-command={k==="wrapThrough"?"docx.462":k==="wrapTopAndBottom"?"docx.461":undefined}>{v}</option>)}
            </select>
          </label>}
        </div>
        {picture&&!picture.problem&&<>
          <Preview d={d} ratio={picture.cx/picture.cy} url={url} index={point} pick={pick} move={move}/>
          <p className="text-xs leading-relaxed text-slate-600">
            본문 흐름 예시 · {picture.inline?"글자처럼 배치된 그림을 띄웁니다. ":""}
            기준 {picture.base.split(" · ").map(k=>baseNames[k]??k).join(" · ")}
          </p>
          <div className="grid grid-cols-4 gap-1.5" role="group" aria-label="본문 방향">
            {Object.entries(sides).map(([k,v],i)=><button key={k} type="button" disabled={vertical}
              aria-pressed={!vertical&&d.side===k} data-command={i?"docx."+(462+i):undefined}
              className={"rounded border py-2 text-xs disabled:opacity-50 "+(!vertical&&d.side===k?"border-blue-700 bg-blue-700 text-white":"border-slate-300")}
              onClick={()=>update({side:k as Side})}>{v}</button>)}
          </div>
          <div className="grid grid-cols-4 gap-2">
            {keys.map((k,i)=><label key={k} className="min-w-0 text-xs">{gaps[k]} (pt)
              <input type="number" min="0" step="any" aria-label={gaps[k]+" 거리"} className={field}
                disabled={vertical&&i>1&&Number(d.gap[k])>=0&&d.gap[k]!==""} data-command={"docx."+(466+i)} value={d.gap[k]}
                onChange={e=>update({gap:{...d.gap,[k]:e.target.value}})}/>
            </label>)}
          </div>
          {contour(d.mode)&&<div className="space-y-2 rounded-lg bg-blue-50 p-3 text-xs text-blue-950" data-command="docx.470">
            <div className="grid grid-cols-3 gap-2">
              <label>윤곽점
                <select className={field} aria-label="윤곽점" value={point} onChange={e=>pick(Number(e.target.value))}>
                  {d.points.slice(0,256).map((_,i)=><option key={i} value={i}>{i+1}번 점</option>)}
                </select>
              </label>
              {(["x","y"] as const).map(axis=><label key={axis}>{axis==="x"?"가로":"세로"} (%)
                <input className={field} type="number" step="any" aria-label={"윤곽 "+axis} disabled={!p}
                  value={p&&Number.isFinite(p[axis])?Number((p[axis]/216).toFixed(4)):""}
                  onChange={e=>move(point,{...p,[axis]:Math.round(e.target.valueAsNumber*216)})}/>
              </label>)}
            </div>
            <div className="flex gap-4 font-medium text-blue-800">
              <button type="button" className="disabled:opacity-40" disabled={!p||d.points.length>=256}
                onClick={()=>{update({points:insertPoint(d.points,point)});pick(point+1);}}>+ 점 추가</button>
              <button type="button" className="disabled:opacity-40" disabled={d.points.length<=3}
                onClick={()=>{update({points:d.points.filter((_,i)=>i!==point)});pick(0);}}>점 삭제</button>
              <button type="button" className="ml-auto" onClick={()=>{update({points:rectangle});pick(0);}}>사각형 복원</button>
            </div>
            <p>그림 위의 점을 끌거나 왼쪽 위 기준으로 좌표를 입력하세요.</p>
          </div>}
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800" onClick={()=>{change(picture?.initial??blank);pick(0);fail("");}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!enabled} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">감싸기 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
