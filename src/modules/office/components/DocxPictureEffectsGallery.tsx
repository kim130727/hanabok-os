import {useEffect,useRef,useState} from "react";
import {LayoutGrid,X} from "lucide-react";
import {edgeKeys,edges,plain,same,styles,tones,type Effects} from "../adapters/office/docxPictureEffects";
import type {PictureSource} from "../adapters/office/docxPictureWrapXml";
import {PictureSample} from "./DocxPictureSample";

const button="rounded-md border px-2 py-2 text-xs disabled:opacity-50 ";
const state=(active:boolean)=>active?"border-blue-600 bg-blue-50 font-semibold text-blue-900":"border-slate-300 bg-white";

function Slider({label,value,min=0,unit="%",command,set}:{
  label:string;value:number;min?:number;unit?:string;command?:string;set:(n:number)=>void;
}) {
  return <label className="block min-w-0 text-xs" data-command={command}>
    <span className="flex items-center justify-between">{label}
      <span className="tabular-nums text-blue-800">{Number(value.toFixed(3))}{unit}</span>
    </span>
    <input type="range" className="mt-1 block w-full accent-blue-700" aria-label={label} min={min} max="100"
      step="1" value={value} onChange={e=>set(e.target.valueAsNumber)}/>
  </label>;
}

export function DocxPictureEffectsGallery({source,close,save}:{
  source:PictureSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [index,choose]=useState(source.selected);
  const picture=source.pictures[index];
  const initial=picture?.effects.initial??plain;
  const [d,change]=useState(initial);
  const [error,fail]=useState("");
  const [image,show]=useState<HTMLImageElement>();
  const problem=picture?.problem||picture?.effects.issue;
  const enabled=picture&&!problem&&!same(initial,d);
  useEffect(()=>{
    const el=ref.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  useEffect(()=>{
    const blob=source.preview(index);
    if (!blob) return;
    const img=new Image(),url=URL.createObjectURL(blob);
    img.onload=()=>show(img);
    img.src=url;
    return ()=>{img.onload=null;URL.revokeObjectURL(url);};
  },[source,index]);
  function update(patch:Partial<Effects>) {change({...d,...patch});fail("");}
  const sample=(style:Effects,small=false)=>image&&picture&&!picture.issue?
    <PictureSample image={image} effects={style} format={picture.format} ratio={picture.cx/picture.cy} small={small}/>:null;
  return <dialog ref={ref} aria-label="그림 효과" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[36rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!enabled) return;
      try {save(source.effectsCopy(index,d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-3 text-blue-950">
        <LayoutGrid size={18}/><h2 className="flex-1 text-base font-semibold">그림 효과</h2>
        <button type="button" aria-label="효과 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-4 py-3">
        <label className="flex items-center gap-3 text-xs font-semibold">본문 그림
          <select className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm font-normal"
            aria-label="본문 그림" value={index} onChange={e=>{
              const i=Number(e.target.value);
              if (i===index) return;
              show(undefined);choose(i);change(source.pictures[i].effects.initial);fail("");
            }}>
            <option value={-1} disabled>그림 선택</option>
            {source.pictures.map((item,i)=><option key={i} value={i}>{i+1}. {item.label}</option>)}
          </select>
        </label>
        {picture&&!problem&&<>
          <div className="rounded-lg bg-slate-100" role="img" aria-label="그림 효과 미리보기">
            {sample(d)??<p className="p-6 text-center text-xs">표시할 미리보기가 없습니다.</p>}
          </div>
          <div className="grid grid-cols-5 gap-1" role="group" aria-label="그림 스타일" data-command="docx.500">
            {Object.entries(styles).map(([name,style])=><button type="button" key={name} aria-pressed={same(style,d)}
              className={"min-w-0 rounded-md border py-1.5 text-xs "+state(same(style,d))} onClick={()=>update(style)}>
              {sample(style,true)}{name}
            </button>)}
          </div>
          <div className="grid grid-cols-2 gap-5">
            <Slider label="밝기" min={-100} command="docx.491" value={d.bright} set={bright=>update({bright})}/>
            <Slider label="대비" min={-100} command="docx.492" value={d.contrast} set={contrast=>update({contrast})}/>
          </div>
          <div className="grid grid-cols-4 gap-1" role="group" aria-label="색상 모드">
            {(Object.keys(tones) as Effects["mode"][]).map((mode,i)=><button key={mode} type="button"
              data-command={i?"docx."+(492+i):undefined} className={button+state(mode===d.mode)}
              aria-pressed={mode===d.mode} onClick={()=>update({mode})}>{tones[mode]}</button>)}
          </div>
          {d.mode==="biLevel"&&<Slider label="흑백 기준" value={d.threshold} set={threshold=>update({threshold})}/>}
          {d.mode==="duotone"&&<div className="grid grid-cols-2 gap-3">
            {(["dark","light"] as const).map(key=><label key={key} className="flex items-center justify-between gap-1 text-xs">
              {key==="dark"?"어두운 색":"밝은 색"}
              <input type="color" className="h-7 w-14" value={d[key]} onChange={e=>update({[key]:e.target.value})}/>
            </label>)}
          </div>}
          <fieldset className="border-t border-slate-200 pt-2">
            <legend className="pr-2 text-xs font-semibold">그림자와 가장자리</legend>
            <div className="grid grid-cols-2 gap-2">
              {edgeKeys.map(k=>{
                const [name,id,radius]=edges[k],value=d[k];
                return <div className="space-y-2 rounded-md bg-slate-50 p-2" key={k} data-command={id}>
                  <label className="flex items-center gap-2 text-xs">
                    <input type="checkbox" className="accent-blue-700" checked={value!==null}
                      onChange={e=>update({[k]:e.target.checked?initial[k]??radius:null})}/>{name}
                  </label>
                  {value!==null&&<Slider label={name+" 반경"} unit="pt" value={value} set={n=>update({[k]:n})}/>}
                </div>;
              })}
            </div>
          </fieldset>
          <p className="text-xs text-slate-500">그림자와 가장자리는 미리보기 크기에 맞춘 예시입니다.</p>
        </>}
      </div>
      {(problem||error)&&<p role="alert" className="px-4 py-2 text-red-700">{problem||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="mr-auto text-blue-800" onClick={()=>update(initial)}>변경 초기화</button>
        <button type="button" className={button+state(false)} onClick={close}>취소</button>
        <button type="submit" disabled={!enabled} className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">효과 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
