import {useEffect,useId,useRef,useState} from "react";
import {Grid2X2,X} from "lucide-react";
import {alignNames,emptyPage,hasPageEdits,modes,sideNames,sides,type PageDraft} from "../adapters/office/docxPageLayout";
import type {PageSource} from "../adapters/office/docxPageXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const pt=(twips:number)=>String(Math.round(twips*5)/100);
function Paper({layout}:{layout:ReturnType<PageSource["layout"]>}) {
  const gridId=useId().replace(/:/g,"");
  const {next:p,top,left,width,height,mode}=layout;
  const rows=p.grid!=="default" && p.line>0;
  const cols=rows && ["linesAndChars","snapToChars"].includes(p.grid);
  const pitch=Math.max(1,p.line||300);
  const step=Math.min(height/5,pitch*1.4);
  const y=p.align==="center"?(height-step*3)/2:p.align==="bottom"?height-step*3:0;
  return <div className="flex items-center gap-5 rounded-lg border border-blue-100 bg-blue-50 px-4 py-3">
    <svg className="h-32 w-28 shrink-0" viewBox={"0 0 "+p.width+" "+p.height} role="img" aria-label="제본과 문서 격자 예시">
      <defs>
        <pattern id={gridId} width={cols?Math.max(30,p.pitch*20):width} height={Math.max(30,pitch)}
          x={left} y={top} patternUnits="userSpaceOnUse">
          <path d={"M0 0H"+width+(cols?" M0 0V"+pitch:"")} stroke="#b2c8e8" strokeWidth="36"/>
        </pattern>
      </defs>
      <rect width={p.width} height={p.height} fill="white" stroke="#7894bc" strokeWidth={120}/>
      <rect x={mode!=="top" && p.rightBind?p.width-p.gutter:0} y={0}
        width={mode==="top"?p.width:p.gutter} height={mode==="top"?p.gutter:p.height} fill="#91b5ea"/>
      <rect x={left} y={top} width={width} height={height} fill={rows?"url(#"+gridId+")":"none"}
        stroke="#6687b1" strokeWidth={65} strokeDasharray="150 90"/>
      {[0,1,2].map(i=><rect key={i} x={left+width*0.06}
        y={top+(p.align==="both"?(height-step)*i/2:y+step*i)+step*0.25}
        width={width*(i===2?0.45:0.82)} height={step*0.45} rx={45} fill="#244777"/>)}
    </svg>
    <div className="min-w-0 space-y-1 text-xs text-blue-950" aria-live="polite">
      <strong className="text-sm">본문 영역 예시</strong>
      <p>{pt(width)} × {pt(height)}pt</p>
      <p>{alignNames[p.align as keyof typeof alignNames]||p.align} 맞춤 · {mode==="top"?"상단":p.rightBind?"오른쪽":"왼쪽"} 제본 {pt(p.gutter)}pt</p>
      <p>{cols?"문자 "+Number(p.pitch.toFixed(3))+"pt · ":""}{rows?"줄 "+pt(p.line)+"pt":"격자 없음"}</p>
    </div>
  </div>;
}

export function DocxPageDialog({source,close,save}:{
  source:PageSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [index,select]=useState(0);
  const [draft,edit]=useState(emptyPage);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const page=source.pages[index];
  function update(patch:Partial<PageDraft>) {edit({...draft,...patch});fail("");}
  const mode=draft.mode||source.mode;
  let layout:ReturnType<PageSource["layout"]>|undefined;
  let invalid="";
  try {layout=source.layout(index,draft);} catch(err) {invalid=(err as Error).message;}
  const changed=hasPageEdits({...draft,mode:draft.mode===source.mode?"":draft.mode});
  const local=hasPageEdits({...draft,mode:""});
  const canSave=changed && !invalid && (!draft.firstEnd || local);
  return <dialog ref={dialog} aria-label="페이지 격자와 제본" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[35rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!canSave) return;
      try { save(source.createCopy(index,draft)); } catch(err) { fail((err as Error).message); }
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Grid2X2 size={19}/><h2 className="flex-1 text-base font-semibold">페이지 격자와 제본</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-2 gap-3">
          <label>문서 전체 제본 방식
            <select className={field} aria-label="제본 방식" disabled={source.lockedMode} value={mode}
              onChange={e=>update({mode:e.target.value,side:e.target.value==="top"?"":draft.side})}>
              {Object.entries(modes).map(([k,v])=><option key={k} value={k} data-command={k==="top"?"docx.363":k==="book"?"docx.361":undefined}>{v}</option>)}
            </select>
          </label>
          <label>편집할 구역
            <select className={field} aria-label="편집할 구역" value={index} disabled={local||!!draft.firstEnd}
              onChange={e=>{select(Number(e.target.value));fail("");}}>
              {source.pages.map((_,i)=><option key={i} value={i}>{i+1}구역 / 총 {source.pages.length}개</option>)}
            </select>
          </label>
        </div>
        {source.lockedMode && <p className="text-xs">기존 인쇄 방식을 유지합니다.</p>}
        {layout?<Paper layout={layout}/>:<p className="rounded bg-red-50 p-3 text-red-800">용지 크기와 입력 범위를 확인하세요.</p>}
        <div className="grid grid-cols-2 gap-3">
          <label>제본 위치
            <select className={field} data-command="docx.362" aria-label="제본 위치" disabled={mode==="top"}
              value={mode==="top"?"top":draft.side||(page.rightBind?"right":"left")} onChange={e=>update({side:e.target.value})}>
              <option value="left">왼쪽</option><option value="right">오른쪽</option>
              {mode==="top" && <option value="top">상단</option>}
            </select>
          </label>
          <label>제본 여백 (pt)
            <input type="number" min="0" max="1584" step="0.05" className={field} data-command="docx.361" aria-label="제본 여백"
              placeholder={pt(page.gutter)} value={draft.gutter} onChange={e=>update({gutter:e.target.value})}/>
          </label>
        </div>
        {index===0 && <label className="block">첫 장 별도 여백
          <select className={field} data-command="docx.364" aria-label="첫 장 마지막 문단"
            value={draft.firstEnd} onChange={e=>update({firstEnd:e.target.value})}>
            <option value="">선택한 구역 전체에 적용</option>
            {source.boundaries.map(b=><option key={b.index} value={b.index}>{b.text} 뒤에서 구역 나누기</option>)}
          </select>
        </label>}
        {draft.firstEnd && <p className="text-xs text-blue-800">선택한 문단 뒤에서 새 페이지를 시작합니다. 구역 설정은 그 앞부분에만 적용됩니다.</p>}
        <div className="grid grid-cols-4 gap-2">
          {sides.map(k=><label key={k} className="min-w-0">{sideNames[k]} (pt)
            <input type="number" className={field} min="0" max="1584" step="0.05" aria-label={sideNames[k]+" 여백"}
              placeholder={pt(page[k])} value={draft.margins[k]} onChange={e=>update({margins:{...draft.margins,[k]:e.target.value}})}/>
          </label>)}
        </div>
        <div className="grid grid-cols-2 gap-3 border-t border-slate-200 pt-3">
          <label>문자 피치 (pt)
            <input type="number" min="0.05" max="1584" step="any" className={field} aria-label="문자 피치" data-command="docx.365"
              placeholder={String(Number(page.pitch.toFixed(3)))} value={draft.pitch} onChange={e=>update({pitch:e.target.value})}/>
          </label>
          <label>줄 피치 (pt)
            <input type="number" min="0.05" max="1584" step="0.05" className={field} aria-label="줄 피치" data-command="docx.366"
              placeholder={page.line?pt(page.line):"유지"} value={draft.line} onChange={e=>update({line:e.target.value})}/>
          </label>
        </div>
        <fieldset>
          <legend>세로 맞춤</legend>
          <div className="mt-1 grid grid-cols-4 gap-1">
            {Object.entries(alignNames).map(([key,name],i)=><button type="button" key={key}
              className="rounded border border-slate-300 px-1 py-2 aria-pressed:border-blue-700 aria-pressed:bg-blue-50 aria-pressed:text-blue-900"
              aria-pressed={(draft.align||page.align)===key} data-command={"docx."+(367+i)}
              onClick={()=>update({align:key})}>{name}</button>)}
          </div>
        </fieldset>
      </div>
      {(invalid||error) && <p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto rounded border border-slate-300 px-3 py-2" onClick={()=>{edit(emptyPage);fail("");}}>입력 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={!canSave}>페이지 적용 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
