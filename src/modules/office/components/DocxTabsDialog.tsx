import {useEffect,useRef,useState} from "react";
import {Ruler,X} from "lucide-react";
import {alignments,decimalSymbol,leaders,tabUnits,updateTab,type TabStop} from "../adapters/office/docxTabs";
import type {TabSource} from "../adapters/office/docxTabsXml";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const action="rounded border border-slate-300 bg-white px-2 py-1.5 text-sm hover:bg-slate-50 disabled:opacity-50";
const locales=[["ko-KR","한국어"],["en-US","영어(미국)"],["de-DE","독일어"],["fr-FR","프랑스어"],["ar-EG","아랍어(이집트)"]];
const empty={position:"",align:"left",leader:"none",old:undefined as number|undefined};

export function DocxTabsDialog({source,close,save}:{
  source:TabSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const position=useRef<HTMLInputElement>(null);
  const [index,select]=useState(source.initial);
  const [edits,change]=useState(new Map<number,TabStop[]>());
  const [draft,set]=useState(empty);
  const [gap,interval]=useState("");
  const [locale,choose]=useState("");
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const row=source.rows[index];
  const direct=edits.get(index)??row.direct;
  const positions=new Set(direct.map(t=>t.pos));
  const shown=[...direct,...row.inherited.filter(t=>!positions.has(t.pos))].sort((a,b)=>a.pos-b.pos);
  const symbol=locale?decimalSymbol(locale):source.decimal||".";
  const pending=draft.old!==undefined || draft.position!=="";
  const bar=draft.align==="bar";
  let invalid="";
  try { if (gap) tabUnits(gap,true); } catch (e) {invalid=(e as Error).message;}
  function reset() {
    set(empty);
    fail("");
  }
  function apply(old?:number,next?:TabStop) {
    const tabs=updateTab(direct,old,next);
    const map=new Map(edits);
    if (tabs.length===row.direct.length && tabs.every((t,i)=>{
      const o=row.direct[i];
      return t.pos===o.pos && t.align===o.align && t.leader===o.leader && t.original===o.original;
    })) map.delete(index);
    else map.set(index,tabs);
    change(map);
    reset();
  }
  function commit() {
    try {
      apply(draft.old,{pos:tabUnits(draft.position),align:draft.align,leader:draft.leader});
    } catch (err) { fail((err as Error).message); }
  }
  return <dialog ref={dialog} aria-label="탭 정지점" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[34rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (pending) {commit(); return;}
      if (invalid || (!edits.size && !gap && !locale)) return;
      try { save(source.createCopy(edits,gap,locale)); } catch(err) { fail((err as Error).message); }
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Ruler size={19}/><h2 className="flex-1 text-base font-semibold">탭 정지점</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <label className="block">대상 문단
          <select className={field} aria-label="대상 문단" disabled={pending} value={index} onChange={e=>{select(Number(e.target.value));reset();}}>
            {source.rows.map((p,i)=><option key={i} value={i}>{edits.has(i)?"* ":""}{p.index+1} · {p.text.slice(0,55)}</option>)}
          </select>
        </label>
        <div className="space-y-3 rounded-lg border border-blue-100 bg-blue-50 p-3">
          <div className="grid grid-cols-3 gap-2">
            <label className="min-w-0">위치 (pt)
              <input className={field} ref={position} aria-label="탭 위치" type="number" min="-1584" max="1584" step="0.05"
                value={draft.position} placeholder="36" onKeyDown={e=>{if(e.key==="Enter"){e.preventDefault();commit();}}}
                onChange={e=>{set({...draft,position:e.target.value});fail("");}}/>
            </label>
            <label className="min-w-0">정렬
              <select className={field} aria-label="탭 정렬" value={draft.align} onChange={e=>set({...draft,align:e.target.value})}>
                {Object.entries(alignments).filter(([v])=>v!=="num" && v!=="clear").map(([v,name])=>
                  <option value={v} key={v} data-command={v==="bar"?"docx.356":undefined}>{name}</option>)}
              </select>
            </label>
            <label className="min-w-0">채움선
              <select className={field} aria-label="채움선" disabled={bar} value={bar?"none":draft.leader}
                onChange={e=>set({...draft,leader:e.target.value})}>
                {Object.entries(leaders).map(([v,name])=><option value={v} key={v}
                  data-command={v==="dot"?"docx.357":v==="hyphen"?"docx.358":v==="underscore"?"docx.359":undefined}>{name}</option>)}
              </select>
            </label>
          </div>
          <div className="flex flex-wrap items-center justify-end gap-2">
            <span className="mr-auto text-xs text-blue-950" aria-live="polite">{bar?"│ 세로선":
              "예시　"+({dot:"········",hyphen:"--------",underscore:"________",heavy:"━━━━",middleDot:"····",none:"　　　"} as Record<string,string>)[draft.leader]+" 123"+symbol+"45"}</span>
            {pending && <button type="button" className={action} onClick={reset}>입력 취소</button>}
            <button type="button" className={action+" text-blue-800"} data-command={draft.old===undefined?"docx.351":"docx.352"}
              disabled={!draft.position} onClick={commit}>{draft.old===undefined?"탭 추가":"수정 적용"}</button>
          </div>
        </div>
        <div>
          <h3 className="font-semibold text-slate-700">문단 탭 {shown.length}개 · {row.style||"기본 스타일"}</h3>
          <ul aria-label="탭 목록" className="mt-1 max-h-60 divide-y divide-slate-200 overflow-y-auto">
            {shown.map(t=>{
              const inherited=!positions.has(t.pos),clear=t.align==="clear",pt=t.pos/20+"pt";
              return <li key={t.pos} className="flex flex-wrap items-center gap-2 py-1.5">
                <strong className="w-16 tabular-nums">{pt}</strong>
                <span className="min-w-0 flex-1">{alignments[t.align]||t.align}
                  {t.leader!=="none" && " · "+(leaders[t.leader]||t.leader)}
                  {inherited && <span className="ml-2 text-xs text-slate-500">상속</span>}
                </span>
                {t.align==="num"?<span className="text-xs">목록에서 수정</span>:inherited?
                  <button type="button" className={action} disabled={pending} data-command="docx.354"
                    aria-label={pt+" 상속 지우기"} onClick={()=>apply(undefined,{pos:t.pos,align:"clear",leader:"none"})}>상속 지우기</button>:
                  <>
                    {!clear && Object.hasOwn(alignments,t.align) && Object.hasOwn(leaders,t.leader) &&
                      <button type="button" className={action} disabled={pending} data-command="docx.352" aria-label={pt+" 수정"}
                        onClick={()=>{set({position:String(t.pos/20),old:t.pos,align:t.align,leader:t.leader});position.current?.focus();}}>수정</button>}
                    <button type="button" className={action} disabled={pending} data-command="docx.353" aria-label={pt+(clear?" 상속 복원":" 삭제")}
                      onClick={()=>apply(t.pos)}>{clear?"상속 복원":"삭제"}</button>
                  </>}
              </li>;
            })}
          </ul>
          {!shown.length && <p className="py-2 text-slate-500">이 문단에는 지정된 탭이 없습니다.</p>}
        </div>
        <fieldset className="min-w-0 border-t border-slate-200">
          <legend className="pr-2 font-semibold text-slate-700">문서 전체</legend>
          <div className="mt-2 grid grid-cols-2 gap-3">
            <label>기본 탭 간격 (pt)
              <input type="number" className={field} aria-label="기본 탭 간격" data-command="docx.355" min="0.05" max="1584" step="0.05"
                value={gap} placeholder={source.interval||"유지"} onChange={e=>{interval(e.target.value);fail("");}}/>
            </label>
            <label>소수점 기준
              <select className={field} aria-label="소수점 기준" data-command="docx.360" value={locale} onChange={e=>{choose(e.target.value);fail("");}}>
                <option value="">현재 설정 유지</option>
                {locales.map(([v,label])=><option key={v} value={v}>{label} ({decimalSymbol(v)})</option>)}
              </select>
            </label>
          </div>
          <p className="mt-2 text-xs text-slate-600">소수점 탭 예시　123{symbol}45　·　본문의 숫자 표기는 유지합니다.</p>
        </fieldset>
      </div>
      {(invalid||error) && <p role="alert" className="px-5 pb-2 text-sm text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-200 p-4">
        <span role="status" className="mr-auto text-xs text-slate-600">{pending?"탭 입력을 적용하세요":"변경 문단 "+edits.size+"개"}</span>
        <button type="button" className={action} onClick={close}>취소</button>
        <button type="submit" disabled={pending||!!invalid||(!edits.size&&!gap&&!locale)}
          className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50">탭 적용 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
