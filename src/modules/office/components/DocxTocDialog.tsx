import {useEffect,useId,useRef,useState} from "react";
import {ListTree,X} from "lucide-react";
import {leaders,type Draft,type Format,type Leader,type Mode} from "../adapters/office/docxToc";
import type {TocSource} from "../adapters/office/docxTocXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";
const levels=Array.from({length:9},(_,i)=>i+1);
const menu=levels.map(n=><option value={n} key={n}>{n}수준</option>);

export function DocxTocDialog({source,close,save}:{
  source:TocSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const hint=useId();
  const ref=useRef<HTMLDialogElement>(null);
  const [d,update]=useState(()=>source.draft(source.existing.length?0:-1));
  const [level,choose]=useState(1);
  const [error,fail]=useState("");
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector("select")?.focus();
    return ()=>dialog.close();
  },[]);
  function change(patch:Partial<Draft>) {fail("");update({...d,...patch});}
  const selected=d.only||level,format=d.formats[selected-1];
  function style(patch:Partial<Format>) {
    change({formats:d.formats.map((f,i)=>i===selected-1?{...f,...patch}:f)});
  }
  let preview:ReturnType<TocSource["preview"]>|undefined,problem="";
  try {preview=source.preview(d);} catch(err) {problem=(err as Error).message;}
  const partial=!!d.only;
  const original=d.target>=0?source.draft(d.target):undefined;
  return <dialog ref={ref} aria-label="목차 설정" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[44rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!preview) return;
      try {save(source.save(d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <ListTree size={18}/><h2 className="flex-1 text-base font-semibold">목차 설정</h2>
        <button type="button" aria-label="목차 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="flex min-h-0 flex-wrap gap-4 overflow-y-auto p-4">
        <section className="min-w-0 flex-1 basis-72 space-y-3">
          {!!source.existing.length&&<label className="block">작업 대상
            <select className={field} aria-label="작업 대상" value={d.target} data-command="docx.557"
              onChange={e=>{choose(1);change(source.draft(Number(e.target.value)));}}>
              <option value="-1">새 목차 삽입</option>
              {source.existing.map((name,i)=><option key={i} value={i}>{name}</option>)}
            </select>
          </label>}
          {original?.mode==="outline"&&d.mode==="outline"&&<label className="block">갱신 범위
            <select className={field} aria-label="갱신 범위" value={d.only} data-command="docx.556"
              onChange={e=>{const only=Number(e.target.value);change({...original,only});choose(only||1);}}>
              <option value="0" data-command="docx.557">전체 갱신</option>{menu}
            </select>
          </label>}
          <label className="block">목차 종류
            <select className={field} aria-label="목차 종류" disabled={partial} value={d.mode} onChange={e=>{
              const mode=e.target.value as Mode;
              const manual=d.manual||preview?.rows.map(r=>[r.level,r.label,r.page].join(" | ")).join("\n")||"";
              change({mode,manual,title:d.title==="목차"||d.title==="표 목차"?mode==="tables"?"표 목차":"목차":d.title});
            }}>
              <option value="outline">자동 목차</option><option value="tables" data-command="docx.559">표 목차</option>
              <option value="manual" data-command="docx.560">수동 목차</option>
            </select>
          </label>
          {!original&&<label className="block">삽입 위치
            <select className={field} aria-label="삽입 위치" data-command="docx.558" value={d.before}
              onChange={e=>change({before:Number(e.target.value)})}>
              {source.paragraphs.map((label,i)=><option key={i} value={i}>{label} 앞</option>)}
              <option value={source.paragraphs.length}>문서 끝</option>
            </select>
          </label>}
          <label className="block">목차 제목
            <input className={field} data-command="docx.551" disabled={partial} value={d.title} maxLength={120}
              placeholder="비우면 제목 생략" onChange={e=>change({title:e.target.value})}/>
          </label>
          {d.mode==="outline"&&<>
            <label className="block">포함할 제목 수준
              <select aria-label="포함할 제목 수준" className={field} disabled={partial} value={d.depth}
                onChange={e=>change({depth:Number(e.target.value)})}>{menu}</select>
            </label>
            <details data-command="docx.552" className="rounded-md border border-slate-200 p-2">
              <summary className="cursor-pointer">사용자 스타일 매핑 ({d.styles.length})</summary>
              {!source.styles.length&&<p>본문에 지정된 스타일이 없습니다.</p>}
              <div className="max-h-44 overflow-y-auto">
                {source.styles.map(name=><label key={name} className="flex items-center justify-between gap-2 text-xs">
                  <span className="min-w-0 flex-1 break-all">{name}</span>
                  <select className={field+" max-w-28"} disabled={partial} aria-label={name+" 매핑"}
                    value={d.styles.find(m=>m.name===name)?.level??0} onChange={e=>{
                      const level=Number(e.target.value),styles=d.styles.filter(m=>m.name!==name);
                      if (level) styles.push({name,level});
                      change({styles});
                    }}><option value="0">기본</option>{menu}</select>
                </label>)}
              </div>
            </details>
          </>}
          {d.mode==="tables"&&<label className="block">표 캡션의 SEQ 이름
            <input className={field} value={d.caption} onChange={e=>change({caption:e.target.value})}/>
          </label>}
          {d.mode==="manual"&&<label className="block">수동 항목
            <textarea aria-label="수동 항목" aria-describedby={hint} className={field} rows={5} value={d.manual} onChange={e=>change({manual:e.target.value})}/>
            <span id={hint} className="text-xs text-slate-600">한 줄에 수준 | 항목 | 쪽 순으로 입력하세요. 예시 1 | 소개 | 3</span>
          </label>}
          <div className="flex items-end gap-3">
            <label className="flex items-center gap-2 pb-2"><input type="checkbox" data-command="docx.554"
              checked={d.numbers} disabled={partial} onChange={e=>change({numbers:e.target.checked})}/>쪽번호 표시</label>
            <label className="min-w-0 flex-1">탭 채움선
              <select className={field} aria-label="탭 채움선" data-command="docx.553" disabled={!d.numbers||partial}
                value={d.leader} onChange={e=>change({leader:e.target.value as Leader})}>
                {Object.entries(leaders).map(([key,label])=><option key={key} value={key}>{label}</option>)}
              </select>
            </label>
          </div>
        </section>
        <section className="min-w-0 flex-1 basis-72 space-y-3">
          <div className="space-y-2 rounded-lg border border-slate-200 p-3" data-command="docx.555">
            <label className="block">수준별 서식
              <select aria-label="서식 수준" className={field} disabled={partial} value={selected}
                onChange={e=>choose(Number(e.target.value))}>{menu}</select>
            </label>
            <div className="grid grid-cols-2 gap-2">
              <label>들여쓰기 (pt)<input type="number" className={field} value={format.indent}
                min={0} max={180} onChange={e=>style({indent:Number(e.target.value)})}/></label>
              <label>글자 크기 (pt)<input type="number" className={field} value={format.size||""}
                min={6} max={36} onChange={e=>style({size:Number(e.target.value)})}/></label>
            </div>
            <label className="flex items-center gap-2"><input type="checkbox" checked={format.bold}
              onChange={e=>style({bold:e.target.checked})}/>굵게</label>
          </div>
          <div aria-label="목차 미리보기" className="max-h-64 space-y-2 overflow-y-auto break-all rounded-lg bg-slate-50 p-3">
            {d.title&&<h3 className="text-center text-base font-semibold">{d.title}</h3>}
            {preview?.rows.map((row,i)=>{
              const f=d.formats[row.level-1];
              return <div key={i} className="flex items-baseline gap-1" style={{paddingLeft:Math.min(80,f.indent),
                fontWeight:f.bold?700:400,fontSize:Math.min(22,f.size*1.2)}}>
                <span>{row.label}</span>
                {d.numbers&&<><span className="min-w-2 flex-1" style={{borderBottom:d.leader==="none"?"none":
                  "1px "+(d.leader==="dot"?"dotted":d.leader==="hyphen"?"dashed":"solid")+" #94a3b8"}}/>
                  <span>{row.page}</span></>}
              </div>;
            })}
          </div>
          {d.numbers&&d.mode!=="manual"&&<p className="text-xs text-slate-600">현재 배치 기준이며 확인할 수 없는 쪽은 물음표로 표시합니다. 삽입 후 Word에서 쪽번호를 갱신하세요.</p>}
          {partial&&<p className="text-xs text-slate-600">선택한 수준만 갱신합니다. 범위를 바꾸면 원래 설정을 다시 불러옵니다.</p>}
          {(error||problem)&&<p role="alert" className="text-red-700">{error||problem}</p>}
        </section>
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!preview} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">목차 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
