import {useEffect,useMemo,useRef,useState} from "react";
import {ListTree,Printer,X} from "lucide-react";
import {downloadName} from "../adapters/office/inputSafety.js";
import {defaultRule,encodeRule,numberedLines,restarts,sameRule,type LineRule} from "../adapters/office/docxLineNumbers";
import type {LineSource} from "../adapters/office/docxLinesXml";
import {linePdf,type Frames} from "../adapters/office/docxLinePrint";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const action="rounded border border-slate-300 bg-white px-3 py-2 disabled:opacity-50";
export function DocxLineDialog({source,layout,title,close,save}:{
  source:LineSource;layout:Frames;title:string;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const job=useRef<AbortController|null>(null);
  const [rules,setRules]=useState(source.rules);
  const [scope,choose]=useState(source.rules.every(r=>sameRule(r,source.rules[0]))?-1:0);
  const [hidden,hide]=useState(source.hidden);
  const [page,go]=useState(0);
  const [error,fail]=useState("");
  const [busy,wait]=useState(false);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>{job.current?.abort();el.close();};
  },[]);
  const mixed=scope<0 && !rules.every(r=>sameRule(r,rules[0]));
  const current=mixed?null:rules[Math.max(0,scope)];
  const draft=current??defaultRule;
  const changed=rules.some((r,i)=>!sameRule(r,source.rules[i])) ||
    hidden.size!==source.hidden.size || Array.from(hidden).some(i=>!source.hidden.has(i));
  const numbered=useMemo(()=>numberedLines(layout.lines,rules,hidden),[layout,rules,hidden]);
  const visible=numbered.filter(r=>r.page===page);
  const [paragraph,pick]=useState(0);
  let invalid="";
  for (const [i,rule] of rules.entries()) {
    if (!rule) continue;
    try {encodeRule(rule);} catch (err) {invalid=(i+1)+"구역 · "+(err as Error).message;break;}
  }
  function update(patch:Partial<LineRule>|null) {
    fail("");
    setRules(rules.map((r,i)=>scope<0 || scope===i?patch?{...draft,...patch}:null:r));
  }
  function toggle(index:number) {
    const next=new Set(hidden);
    if (!next.delete(index)) next.add(index);
    hide(next);
    fail("");
  }
  function select(index:number) {
    pick(index);
    const line=numbered.find(r=>r.paragraph===index);
    if (line) go(line.page);
  }
  async function printPdf() {
    const controller=new AbortController();
    job.current=controller;
    wait(true);
    fail("");
    try {
      const data=await linePdf(layout,numbered,controller.signal);
      if (controller.signal.aborted) return;
      const url=URL.createObjectURL(new Blob([new Uint8Array(data)],{type:"application/pdf"}));
      const link=document.createElement("a");
      link.href=url;
      link.download=downloadName(title.replace(/\.docx$/i,"")+"-줄번호","pdf");
      link.click();
      setTimeout(()=>URL.revokeObjectURL(url),15000);
    } catch (err) {
      if (!controller.signal.aborted) fail(err instanceof Error?err.message:"인쇄용 문서를 만들 수 없습니다.");
    } finally {if (!controller.signal.aborted) wait(false);}
  }
  return <dialog ref={dialog} aria-label="줄 번호 설정" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[35rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (invalid || busy || !changed) return;
      try {save(source.createCopy(rules,hidden));} catch (err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <ListTree size={19}/><h2 className="flex-1 text-base font-semibold">줄 번호 설정</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <fieldset className="min-h-0 min-w-0 space-y-3 overflow-y-auto px-5 py-4" disabled={busy}>
        <div className="grid grid-cols-2 gap-3">
          <label>적용 범위
            <select className={field} aria-label="적용 범위" value={scope} onChange={e=>{
              const target=Number(e.target.value);
              choose(target);fail("");
              select(Math.max(0,source.paragraphs.findIndex(p=>target<0||p.section===target)));
            }}>
              <option value="-1" data-command="docx.371">전체 문서</option>
              {rules.map((r,i)=><option key={i} data-command="docx.372" value={i}>{i+1}구역 · {r?"켬":"끔"}</option>)}
            </select>
          </label>
          <label>번호 매기기
            <select className={field} aria-label="번호 매기기" value={mixed?"mixed":current?.restart??"off"}
              onChange={e=>update(e.target.value==="off"?null:{restart:e.target.value})}>
              {mixed && <option value="mixed" disabled>구역별 설정 유지</option>}
              <option value="off">없음</option>
              {Object.entries(restarts).map(([k,label])=><option value={k} key={k}
                data-command={k==="newPage"?"docx.373":k==="continuous"?"docx.374":"docx.372"}>{label}</option>)}
            </select>
          </label>
        </div>
        <fieldset disabled={!current} className="grid min-w-0 grid-cols-3 gap-2">
          <label className="min-w-0">시작 번호
            <input className={field} aria-label="시작 번호" data-command="docx.375" type="number" min="1" max="32768" step="1"
              value={draft.start} onChange={e=>update({start:e.target.value})}/>
          </label>
          <label className="min-w-0">표시 간격
            <input className={field} aria-label="표시 간격" data-command="docx.376" type="number" min="1" max="100" step="1"
              value={draft.every} onChange={e=>update({every:e.target.value})}/>
          </label>
          <label className="min-w-0">거리 (pt)
            <input className={field} aria-label="본문과 번호 거리" data-command="docx.377" type="number" min="0" max="1584" step="0.05"
              value={draft.distance} placeholder="자동" onChange={e=>update({distance:e.target.value})}/>
          </label>
        </fieldset>
        <p className="text-xs text-slate-600">표시 간격을 5로 지정하면 5의 배수에만 번호가 표시됩니다.</p>
        <section className="rounded-lg border border-blue-100 bg-blue-50 p-3">
          <div className="mb-2 flex items-center justify-between gap-2">
            <strong className="text-blue-950">줄 번호 미리보기</strong>
            <select aria-label="미리보기 페이지" className="rounded border border-blue-200 bg-white px-2 py-1"
              value={page} onChange={e=>{
                const target=Number(e.target.value);
                go(target);
                const first=numbered.find(r=>r.page===target);
                if (first) pick(first.paragraph);
              }}>
              {layout.frames.map((_,i)=><option key={i} value={i}>{i+1}쪽</option>)}
            </select>
          </div>
          <div className="max-h-44 overflow-y-auto rounded border border-blue-100 bg-white py-1">
            {visible.map((r,i)=><button key={i} type="button" data-paragraph={r.paragraph}
              aria-pressed={paragraph===r.paragraph} onClick={()=>pick(r.paragraph)}
              className="flex w-full items-center px-2 py-1 text-left hover:bg-slate-50 aria-pressed:bg-blue-100">
              <span className="w-12 shrink-0 text-right text-xs font-semibold tabular-nums text-blue-800"
                style={{marginRight:Math.min(72,r.gap*4/3)}} data-line-number={r.label}>{r.label}</span>
              <span className="truncate">{r.text}</span>
            </button>)}
            {!visible.length && <p className="p-2 text-slate-600">표시할 본문 줄이 없습니다.</p>}
          </div>
          {layout.problem && <p className="mt-2 text-xs text-amber-800">{layout.problem}</p>}
        </section>
        <label className="block">대상 문단
          <select className={field} aria-label="대상 문단" disabled={!source.paragraphs.length} value={paragraph}
            onChange={e=>select(Number(e.target.value))}>
            {source.paragraphs.map((p,i)=><option key={i} value={i}>{p.section+1}구역 · {i+1} · {p.text.slice(0,46)||"빈 문단"}</option>)}
          </select>
        </label>
        <label className="flex items-center gap-2">
          <input type="checkbox" data-command="docx.378" disabled={!source.paragraphs.length} checked={hidden.has(paragraph)}
            onChange={()=>toggle(paragraph)}/>선택한 문단 줄 번호 숨기기
        </label>
        <p className="text-xs leading-relaxed text-slate-600" data-command="docx.380">
          표 안과 각주에는 번호를 표시하지 않습니다. 표 한 개는 한 줄로 셉니다. 인쇄용 PDF는 화면에 그려진 페이지에 번호를 붙입니다.
        </p>
      </fieldset>
      {(invalid||error) && <p role="alert" className="px-5 pb-2 text-red-700">{invalid||error}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className={action+" mr-auto flex items-center gap-1"} data-command="docx.379"
          disabled={busy||!!invalid||!!layout.problem||!numbered.some(r=>r.label)} onClick={()=>void printPdf()}>
          <Printer size={16}/>{busy?"생성 중":"인쇄용 PDF"}</button>
        <button type="button" className={action} onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={busy||!!invalid||!changed}>줄 번호 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
