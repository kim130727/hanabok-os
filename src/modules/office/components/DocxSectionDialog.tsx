import {useEffect,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {edges,formats,paperName,papers,sectionLayout,separators,type SectionValues} from "../adapters/office/docxSections";
import type {SectionSource} from "../adapters/office/docxSectionXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const grid="grid min-w-0 grid-cols-2 gap-3 sm:grid-cols-4";
export function DocxSectionDialog({source,close,save}:{
  source:SectionSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const {sections,limit}=source;
  const [index,choose]=useState(0);
  const [target,move]=useState(0);
  const [balance,setBalance]=useState(source.balanced);
  const info=sections[index];
  const [draft,change]=useState(info.values);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const edited=(Object.keys(draft) as (keyof SectionValues)[]).some(k=>draft[k]!==info.values[k])||target!==index;
  function select(i:number) {
    choose(i);move(i);change(sections[i].values);fail("");
  }
  function update(values:Partial<SectionValues>) {change({...draft,...values});fail("");}
  let layout,invalid="";
  try {layout=sectionLayout(info,draft);} catch(err) {invalid=(err as Error).message;}
  const landscape=Number(draft.width)>Number(draft.height);
  function number(k:keyof SectionValues,label:string,command:string,integer=false,disabled=false) {
    return <label key={k} className="min-w-0">{label}
      <input aria-label={label} data-command={command} type="number" className={field} value={draft[k]}
        disabled={disabled} step={integer?1:0.05} placeholder={k==="start"?"이어서":""}
        onChange={e=>update({[k]:e.target.value})}/>
    </label>;
  }
  const disabled=!!invalid||(!edited&&balance===source.balanced);
  return <dialog ref={dialog} aria-label="구역 속성" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[42rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (disabled) return;
      try {save(source.createCopy(index,draft,target,balance));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">구역 속성</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-2 gap-3">
          <label className="min-w-0">편집할 구역
            <select aria-label="편집할 구역" className={field} value={index} disabled={edited} onChange={e=>select(Number(e.target.value))}>
              {sections.map((s,i)=><option key={i} value={i}>{i+1}구역 · {s.title}</option>)}
            </select>
          </label>
          <label className="min-w-0">저장 후 위치
            <select aria-label="저장 후 위치" className={field} data-command="docx.390" value={target} disabled={!!limit}
              onChange={e=>move(Number(e.target.value))}>
              {sections.map((_,i)=><option key={i} value={i}>{i+1}번째{i===index?" (현재)":""}</option>)}
            </select>
          </label>
        </div>
        {limit && <p className="text-xs text-slate-600">{limit}</p>}
        <section className="rounded-lg border border-blue-100 bg-blue-50 p-3">
          <div className="mb-2 flex flex-wrap items-center justify-between gap-1 text-blue-950">
            <strong>용지와 여백 (pt)</strong>
            {layout && <span className="text-xs tabular-nums">본문 {layout.bodyWidth/20} × {layout.bodyHeight/20} pt</span>}
          </div>
          <div className={grid}>
            <label>용지 크기
              <select className={field} aria-label="용지 크기" data-command="docx.381" value={paperName(draft)}
                onChange={e=>{
                  const [w,h]=papers[e.target.value as keyof typeof papers];
                  update({width:String((landscape?h:w)/20),height:String((landscape?w:h)/20)});
                }}>
                <option value="" disabled>직접 입력</option>
                {Object.keys(papers).map(k=><option key={k}>{k}</option>)}
              </select>
            </label>
            <label>용지 방향
              <select className={field} aria-label="용지 방향" data-command="docx.388" value={landscape?"landscape":"portrait"}
                onChange={()=>update({width:draft.height,height:draft.width})}>
                <option value="portrait">세로</option><option value="landscape">가로</option>
              </select>
            </label>
            {number("width","너비","docx.381")}{number("height","높이","docx.381")}
            {(Object.keys(edges) as (keyof typeof edges)[]).map(k=>number(k,edges[k]+" 여백",k==="gutter"?"docx.383":"docx.382"))}
            {number("columns","단 수","docx.384",true,info.unequal)}
            {number("gap","단 간격","docx.384",false,info.unequal||draft.columns==="1")}
          </div>
          {info.unequal&&<p className="mt-2 text-xs">개별 단 너비와 간격은 원본 설정을 유지합니다.</p>}
        </section>
        <section>
          <h3 className="mb-2 font-semibold text-blue-950">쪽번호</h3>
          <div className={grid}>
            <label>번호 형식
              <select className={field} aria-label="번호 형식" data-command="docx.385" value={draft.format}
                onChange={e=>update({format:e.target.value})}>
                {!Object.hasOwn(formats,draft.format)&&<option value={draft.format}>원본 형식</option>}
                {Object.entries(formats).map(([k,v])=><option key={k} value={k} data-command={k.endsWith("Roman")?"docx.386":"docx.385"}>{v}</option>)}
              </select>
            </label>
            {number("start","시작 쪽번호","docx.385",true)}
            <label>장 번호
              <select className={field} aria-label="장 번호" data-command="docx.387" value={draft.chapter}
                onChange={e=>update({chapter:e.target.value})}>
                <option value="">포함 안 함</option>
                {Array.from({length:9},(_,i)=><option key={i} value={i+1}>제목 {i+1}</option>)}
              </select>
            </label>
            <label>구분 기호
              <select className={field} aria-label="구분 기호" disabled={!draft.chapter} value={draft.separator}
                onChange={e=>update({separator:e.target.value})}>
                {Object.entries(separators).map(([k,v])=><option key={k} value={k}>{v}</option>)}
              </select>
            </label>
          </div>
          <p className="mt-2 text-xs text-slate-600">쪽번호 필드가 있는 문서에 적용됩니다. 장 번호는 번호가 매겨진 제목이 필요합니다.</p>
        </section>
        <label className="flex items-center gap-2 border-t border-slate-200 pt-3">
          <input type="checkbox" data-command="docx.389" checked={balance} onChange={e=>setBalance(e.target.checked)}/>
          연속 구역의 단 높이 균형 맞추기 (문서 전체)
        </label>
      </div>
      {(invalid||error)&&<p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="mr-auto text-blue-800 disabled:opacity-50" disabled={!edited&&balance===source.balanced}
          onClick={()=>{select(index);setBalance(source.balanced);}}>변경 초기화</button>
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={disabled}>구역 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
