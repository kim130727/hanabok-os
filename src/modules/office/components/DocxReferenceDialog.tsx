import {useEffect,useRef,useState} from "react";
import {Bookmark,X} from "lucide-react";
import {actions,type Action,type Request} from "../adapters/office/docxReferences";
import type {ReferenceSource} from "../adapters/office/docxReferenceXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm";
const groups:[string,Action[]][]=[
  ["링크",["mail","file","heading"]],["북마크",["range","rename","remove"]],
  ["필드",["REF","PAGEREF","NOTEREF","broken"]],
];
export function DocxReferenceDialog({source,close,save}:{
  source:ReferenceSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const {paragraphs,targets,selected,broken}=source;
  const headings=paragraphs.filter(p=>p.heading);
  const [d,setDraft]=useState<Request>({action:"mail",at:selected,end:selected,target:targets[0]??"",value:"",label:""});
  const [error,fail]=useState("");
  function change(patch:Partial<Request>) {
    fail("");
    setDraft(prev=>({...prev,...patch}));
  }
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    return ()=>dialog.close();
  },[]);
  const {action,at,end,value,label,target}=d;
  const link=action==="mail"||action==="heading",range=action==="range";
  const fieldCode=action==="REF"||action==="PAGEREF"||action==="NOTEREF";
  const inspect=action==="file"||action==="broken";
  const needsTarget=fieldCode||action==="rename"||action==="remove";
  const input=action==="mail"?"이메일 주소":action==="file"?"파일 경로 또는 링크":
    action==="rename"?"새 이름":range?"북마크 이름":"";
  let result="",problem="";
  try {result=source.preview(d);} catch(err) {problem=(err as Error).message;}
  return <dialog ref={ref} aria-label="북마크와 상호 참조" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[30rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (problem||inspect) return;
      try {save(source.save(d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <Bookmark size={18}/><h2 className="flex-1 text-base font-semibold">북마크와 상호 참조</h2>
        <button type="button" aria-label="참조 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-4 py-3">
        <label className="block">작업
          <select aria-label="참조 작업" className={field} value={action} onChange={e=>{
            const next=e.target.value as Action;
            change({action:next,value:"",label:"",end:next==="heading"?
              (headings.find(p=>p.index!==at)??headings[0])?.index??-1:at});
          }}>
            {groups.map(([group,items])=><optgroup key={group} label={group}>
              {items.map(op=><option key={op} value={op} data-command={actions[op][1]}>{actions[op][0]}</option>)}
            </optgroup>)}
          </select>
        </label>
        {(link||range||fieldCode)&&<label className="block">{range?"시작 문단":"삽입 문단 끝"}
          <select className={field} value={at} onChange={e=>{
            const i=Number(e.target.value);
            change({at:i,end:range?Math.max(i,end):end});
          }}>{paragraphs.map(p=><option key={p.index} value={p.index}>{p.label}</option>)}</select>
        </label>}
        {(range||action==="heading")&&<label className="block">{range?"마지막 문단":"대상 제목"}
          <select className={field} value={end} onChange={e=>change({end:Number(e.target.value)})}>
            {!range&&!headings.length&&<option value="-1">제목 문단 없음</option>}
            {(range?paragraphs:headings).map(p=><option key={p.index} value={p.index}>{p.label}</option>)}
          </select>
        </label>}
        {needsTarget&&<label className="block">대상 북마크
          <select className={field} value={target} onChange={e=>change({target:e.target.value})}>
            {!targets.length&&<option value="">북마크 범위 추가로 먼저 만드세요</option>}
            {targets.map(name=><option key={name}>{name}</option>)}
          </select>
        </label>}
        {input&&<label className="block">{input}
          <input className={field} autoComplete="off" value={value} onChange={e=>change({value:e.target.value})}
            placeholder={action==="mail"?"name@example.org":action==="file"?"경로를 열지 않고 검사합니다":"예시_제목"}/>
        </label>}
        {link&&<label className="block">표시 문구
          <input className={field} value={label} maxLength={256} placeholder="비워 두면 주소 또는 제목 표시"
            onChange={e=>change({label:e.target.value})}/>
        </label>}
        <div className="break-all rounded-lg bg-slate-50 p-3 text-sm" aria-live="polite">
          <p className="mb-1 text-xs font-semibold text-slate-600">{inspect?"검사 결과":"저장 미리보기"}</p>
          {problem||error?<p role="alert" className="text-red-700">{error||problem}</p>:
            <p className="max-h-28 overflow-y-auto text-blue-900">{result}</p>}
          {action==="broken"&&<ul>{broken.map((item,i)=><li key={i}>{item}</li>)}</ul>}
          {fieldCode&&<p className="mt-2 text-xs text-slate-600">현재 결과를 저장합니다. 문서 배치가 바뀌면 Word에서 필드를 업데이트하세요.</p>}
        </div>
        {action!=="broken"&&broken.length>0&&<button type="button" className="text-sm text-amber-800 underline"
          onClick={()=>change({action:"broken"})}>끊어진 본문 참조 {broken.length}개 확인</button>}
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>{inspect?"닫기":"취소"}</button>
        {!inspect&&<button type="submit" disabled={!!problem} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">참조 사본 저장</button>}
      </footer>
    </form>
  </dialog>;
}
