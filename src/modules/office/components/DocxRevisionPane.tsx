import {useEffect,useRef,useState} from "react";
import {ArrowLeft,ArrowRight,PanelRight,X} from "lucide-react";
import {actions,step,visible,type Action,type Change,type Request} from "../adapters/office/docxRevisions";
import type {RevisionSource} from "../adapters/office/docxRevisionsXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm";
const btn="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm disabled:opacity-50";
const primary="rounded-md bg-blue-700 px-3 py-2 text-sm text-white disabled:opacity-50";
const author=(s:string)=>s||"작성자 미상";

export function DocxRevisionPane({source,close,save,reveal}:{
  source:RevisionSource;close:()=>void;save:(bytes:Uint8Array)=>void;reveal:(item:Change)=>Promise<boolean>;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const {list,editable,styles,rows,paragraphs}=source;
  const authors=[...new Set(list.map(c=>c.author))];
  const [filter,choose]=useState(-1);
  const [selected,select]=useState(0);
  const [message,report]=useState("");
  const [create,toggle]=useState(false);
  const [d,update]=useState<Request>({action:"rowIn",author:"",at:0,offset:1,column:0,style:[...styles.keys()][0]??""});
  const ids=visible(list,authors[filter]??null),item=list[selected];
  const table=["rowIn","rowOut","merge"].includes(d.action);
  const targets=table?rows.map(r=>r.label):paragraphs;
  useEffect(()=>{
    const el=ref.current!;
    el.showModal();
    el.querySelector("select")?.focus();
    return ()=>el.close();
  },[]);
  function change(patch:Partial<Request>) {report("");update({...d,...patch});}
  const navigation=useRef(0);
  async function jump(i:number) {
    const request=++navigation.current;
    select(i);
    const c=list[i];
    report("");
    const found=c&&await reveal(c).catch(()=>false);
    if (request===navigation.current) report(c&&!found?"편집기에서 이 변경의 위치를 찾지 못했습니다. 목록에서 내용을 확인하세요.":"");
  }
  function write(accept?:boolean) {
    try {save(create?source.record(d):source.decide(selected,!!accept));}
    catch(err) {report((err as Error).message);}
  }
  return <dialog ref={ref} aria-label="변경 목록" onCancel={close}
    onKeyDown={e=>{
      e.stopPropagation();
      if (!create&&e.altKey&&["ArrowUp","ArrowDown"].includes(e.key)) {
        e.preventDefault();jump(step(ids,selected,e.key==="ArrowUp"?-1:1));
      }
    }}
    className="my-auto ml-auto mr-2 w-[27rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex max-h-[94dvh] flex-col text-sm">
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <PanelRight size={18}/><h2 className="flex-1 text-base font-semibold">변경 목록</h2>
        {editable&&<button className={btn} onClick={()=>{toggle(!create);report("");}}>{create?"목록으로":"변경 기록"}</button>}
        <button aria-label="변경 목록 닫기" onClick={close}><X size={18}/></button>
      </header>
      <section className="min-h-0 space-y-3 overflow-y-auto p-4">
        {create?<div className="space-y-3">
          <label className="block">작성자
            <input className={field} maxLength={80} data-command="docx.581" value={d.author} onChange={e=>change({author:e.target.value})}/>
          </label>
          <label className="block">변경 종류
            <select aria-label="변경 종류" className={field} value={d.action} onChange={e=>change({action:e.target.value as Action,at:0,column:0})}>
              {(Object.keys(actions) as Action[]).map(a=><option key={a} data-command={actions[a][1]} value={a}>{actions[a][0]}</option>)}
            </select>
          </label>
          <label className="block">{table?"기준 행":"기준 문단"}
            <select aria-label="변경 대상" className={field} value={d.at} onChange={e=>change({at:Number(e.target.value),column:0})}>
              {!targets.length&&<option>대상 없음</option>}
              {targets.map((label,i)=><option key={i} value={i}>{label}</option>)}
            </select>
          </label>
          {d.action==="rowIn"&&<p>기준 행 바로 아래에 빈 행을 추가합니다.</p>}
          {d.action==="join"&&<p>다음 문단과 합치도록 문단 끝을 삭제 표시합니다.</p>}
          {d.action==="merge"&&<label className="block">아래 빈 셀과 병합할 열
            <select aria-label="병합할 열" className={field} value={d.column} onChange={e=>change({column:Number(e.target.value)})}>
              {Array.from({length:rows[d.at]?.count??0},(_,i)=><option key={i} value={i}>{i+1}열</option>)}
            </select>
          </label>}
          {d.action==="split"&&<label className="block">나눌 위치 (글자 뒤)
            <input className={field} type="number" min="1" value={d.offset} onChange={e=>change({offset:Number(e.target.value)})}/>
          </label>}
          {d.action==="style"&&<label className="block">새 문단 스타일
            <select className={field} aria-label="새 문단 스타일" value={d.style} onChange={e=>change({style:e.target.value})}>
              {[...styles].map(([key,label])=><option key={key} value={key}>{label}</option>)}
            </select>
          </label>}
          <p className="text-xs text-slate-600">현재 시각과 작성자를 기록합니다. 사본을 열어 변경을 검토할 수 있습니다.</p>
        </div>:<>
          <label className="block">작성자 필터
            <select aria-label="작성자 필터" data-command="docx.589" className={field} value={filter}
              onChange={e=>{const i=Number(e.target.value);choose(i);jump(visible(list,authors[i]??null)[0]??-1);}}>
              <option value="-1">모든 작성자</option>
              {authors.map((a,i)=><option key={i} value={i}>{author(a)}</option>)}
            </select>
          </label>
          <div className="flex items-center gap-2" data-command="docx.590">
            <span className="flex-1" aria-live="polite">{ids.indexOf(selected)+1} / {ids.length}건</span>
            <button className={btn} disabled={!ids.length} aria-label="목록 이전 변경" title="Alt + ↑"
              onClick={()=>jump(step(ids,selected,-1))}><ArrowLeft size={16}/></button>
            <button className={btn} disabled={!ids.length} aria-label="목록 다음 변경" title="Alt + ↓"
              onClick={()=>jump(step(ids,selected,1))}><ArrowRight size={16}/></button>
          </div>
          <select className={field} size={5} aria-label="변경 항목" value={selected} onChange={e=>jump(Number(e.target.value))}>
            {ids.map(i=><option key={i} value={i}>{list[i].label} · {author(list[i].author)} · {list[i].location}</option>)}
          </select>
          {item?<div className="space-y-2 break-words">
            <h3 className="font-semibold text-blue-950">{item.label} · {item.location}</h3>
            <p data-command="docx.581">{author(item.author)}</p>
            <p data-command="docx.582" className="text-xs text-slate-600">{item.date||"시각 정보 없음"}</p>
            {["변경 전","변경 후"].map((label,i)=><div key={label} className={i?"rounded-md bg-emerald-50 p-3":"rounded-md bg-rose-50 p-3"}>
              <strong>{label}</strong><p className="mt-1 max-h-24 overflow-auto whitespace-pre-wrap">{(i?item.after:item.before)||"없음"}</p>
            </div>)}
            {item.label==="셀 세로 병합"&&<p className="text-xs">연결된 위아래 셀의 변경은 함께 처리합니다.</p>}
          </div>:<p>본문에 추적된 변경이 없습니다.</p>}
          {!editable&&<p>읽기 전용으로 검토하고 있습니다.</p>}
        </>}
      </section>
      {message&&<p role="alert" className="px-4 py-2 text-red-700">{message}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        <button className={btn} onClick={close}>닫기</button>
        {create?<button className={primary} disabled={!targets.length||!d.author.trim()} onClick={()=>write()}>기록한 사본 저장</button>:
          editable&&item&&<>
            <button className={btn} onClick={()=>write(false)}>거부한 사본 저장</button>
            <button className={primary} onClick={()=>write(true)}>승인한 사본 저장</button>
          </>}
      </footer>
    </div>
  </dialog>;
}
