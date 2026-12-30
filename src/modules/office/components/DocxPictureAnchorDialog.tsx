import {useEffect,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {changes,horizontal,policy,preset,vertical,type Placement} from "../adapters/office/docxPictureAnchor";
import type {PictureSource} from "../adapters/office/docxPictureWrapXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const blank:Placement={x:{base:"column",pt:"0"},y:{base:"paragraph",pt:"0"},locked:false};

function Diagram({d,url,ratio}:{d:Placement;url:string;ratio:number}) {
  const dx=Number(d.x.pt)||0,dy=Number(d.y.pt)||0;
  const scale=Math.min(1,140/Math.abs(dx),64/Math.abs(dy));
  const w=Math.min(92,60*ratio),h=w/ratio;
  const x=176-w/2-dx*scale/2,y=76-h/2-dy*scale/2;
  const left=x+dx*scale,top=y+dy*scale;
  return <svg viewBox="0 0 352 152" className="w-full rounded-lg bg-slate-50" style={{height:154}}
    role="img" aria-label="기준점에서 그림 왼쪽 위까지의 가로 세로 이동 예시">
    <path d={`M 8 ${y} H344 M${x} 8 V144`} stroke="#94a3b8" strokeDasharray="4 4"/>
    <rect x={left} y={top} width={w} height={h} fill="#dbeafe" stroke="#2563eb"/>
    {url&&<image href={url} x={left} y={top} width={w} height={h}/>}
    <path d={`M${x} ${y} H${left} V${top}`} stroke="#1d4ed8" strokeWidth="2" fill="none"/>
    <circle cx={x} cy={y} r="4" fill="#1d4ed8" stroke="white"/>
  </svg>;
}

export function DocxPictureAnchorDialog({source,save,close}:{
  source:PictureSource;save:(bytes:Uint8Array)=>void;close:()=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const [index,choose]=useState(source.selected);
  const picture=source.pictures[index];
  const [d,change]=useState(picture?.placement??blank);
  const [error,fail]=useState("");
  const [url,setUrl]=useState("");
  useEffect(()=>{
    const image=source.preview(index);
    const href=image?URL.createObjectURL(image):"";
    setUrl(href);
    return ()=>{if (href) URL.revokeObjectURL(href);};
  },[index,source]);
  function update(next:Placement) {change(next);fail("");}
  const locked=picture?.placement.locked&&d.locked;
  let invalid=picture?.positionProblem??"",enabled=false;
  if (picture&&!invalid) {
    try {
      const diff=changes(picture.placement,d);
      enabled=picture.inline||diff.x||diff.y||diff.locked;
    } catch(err) {invalid=(err as Error).message;}
  }
  function row(key:"x"|"y",name:string,choices:typeof horizontal|typeof vertical) {
    const axis=d[key];
    return <div className="grid grid-cols-2 gap-3">
      <label>{name} 기준
        <select aria-label={name+" 기준"} className={field} disabled={locked} value={axis.base}
          onChange={e=>update({...d,[key]:{base:e.target.value,pt:e.target.value?axis.pt:"0"}})}>
          {!picture.placement[key].base&&<option value="">기존 설정 유지</option>}
          {Object.entries(choices).map(([value,[label,id]])=>
            <option key={value} data-command={id} value={value}>{label}</option>)}
        </select>
      </label>
      <label className="min-w-0">{name} 위치 (pt)
        <input type="number" step="any" className={field} aria-label={name+" 위치"} disabled={locked||!axis.base}
          value={axis.base?axis.pt:""} onChange={e=>update({...d,[key]:{...axis,pt:e.target.value}})}/>
      </label>
    </div>;
  }
  return <dialog ref={dialog} aria-label="그림 위치" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[31rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!enabled) return;
      try {save(source.placeCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">그림 위치</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-3">
        <label className="block">본문 그림
          <select className={field} aria-label="본문 그림" value={index} onChange={e=>{
            const i=Number(e.target.value);
            choose(i);update(source.pictures[i].placement);
          }}>
            <option value={-1} disabled>그림 선택</option>
            {source.pictures.map((item,i)=><option key={i} value={i}>{i+1}. {item.label}</option>)}
          </select>
        </label>
        {picture&&!picture.positionProblem&&<>
          {d.x.base&&d.y.base&&!invalid&&<Diagram d={d} url={url} ratio={picture.cx/picture.cy}/>}
          <p className="text-xs leading-relaxed text-slate-600">
            {d.x.base&&d.y.base?"파란 점은 기준점입니다. 양수는 오른쪽과 아래로 이동하며 큰 거리는 축소해 표시합니다.":
              "기존 설정은 그대로 저장됩니다. 새 기준을 고르면 해당 축의 정렬이나 비율을 수치로 바꿉니다."}
          </p>
          {row("x","가로",horizontal)}
          {row("y","세로",vertical)}
          <div className="grid grid-cols-2 gap-2" role="group" aria-label="이동 방식">
            {(["move","fixed"] as const).map(mode=><button type="button" key={mode} disabled={locked}
              aria-pressed={policy(d)===mode} data-command={mode==="move"?"docx.479":"docx.480"}
              className={"rounded border py-2 text-sm disabled:opacity-50 "+(policy(d)===mode?
                "border-blue-700 bg-blue-700 text-white":"border-slate-300")}
              onClick={()=>update(preset(d,mode))}>{mode==="move"?"텍스트와 함께 이동":"페이지 위치 고정"}</button>)}
          </div>
          <label className="flex items-center gap-2">
            <input type="checkbox" data-command="docx.478" checked={d.locked}
              onChange={e=>update({...d,locked:e.target.checked})}/>앵커 잠금
          </label>
          <p className="rounded-lg bg-blue-50 p-3 text-xs leading-relaxed text-blue-950">
            {locked?"좌표를 바꾸려면 앵커 잠금을 해제하세요.":"기준을 바꾸면 같은 수치라도 그림 위치가 달라질 수 있습니다."}
            {picture.inline&&" 글자처럼 배치된 그림은 사각형 감싸기로 띄웁니다."}
          </p>
        </>}
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800" onClick={()=>{update(picture?.placement??blank);}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!enabled} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">위치 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
