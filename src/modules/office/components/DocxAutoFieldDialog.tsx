import {useEffect,useRef,useState} from "react";
import {Calculator,X} from "lucide-react";
import {autoKinds,autoFields,initial,operators,type AutoKind,type Code,type Operator} from "../adapters/office/docxAutoFields";
import type {Draft,AutoFieldSource} from "../adapters/office/docxAutoFieldXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-sm";

export function DocxAutoFieldDialog({source,kind,close,save}:{
  source:AutoFieldSource;kind:AutoKind;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  function defaults(k:AutoKind) {
    return initial(k,k==="DOCPROPERTY"?source.properties[0]:k==="STYLEREF"?source.styles[0]:k==="SEQ"?"Figure":"");
  }
  const [draft,update]=useState<Draft>({at:source.selected,existing:-1,code:defaults(kind),
    table:0,target:"",formula:"=SUM(ABOVE)"});
  const [error,fail]=useState("");
  function change(patch:Partial<Draft>) {fail("");update({...draft,...patch});}
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector("select")?.focus();
    return ()=>dialog.close();
  },[]);
  const current=source.existing[draft.existing],code=current?.code??draft.code;
  const k=code.kind;
  function edit(patch:Partial<Code>) {change({code:{...code,...patch}});}
  function input(key:"input"|"left"|"right"|"yes"|"no"|"start",label:string,hint?:string) {
    return <label className="block min-w-0">{label}
      <input className={field} value={code[key]} autoComplete="off" placeholder={hint}
        onChange={e=>edit({[key]:e.target.value})}/>
    </label>;
  }
  const choices=k==="DOCPROPERTY"?source.properties:source.styles;
  let result:ReturnType<AutoFieldSource["preview"]>|undefined,problem="";
  try {result=source.preview(draft);} catch(err) {problem=(err as Error).message;}
  return <dialog ref={ref} aria-label="계산 및 자동 필드" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[30rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!result) return;
      try {save(source.save(draft));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <Calculator size={18}/><h2 className="flex-1 text-base font-semibold">계산 및 자동 필드</h2>
        <button type="button" aria-label="필드 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-3 overflow-y-auto px-4 py-3">
        {!!source.existing.length&&<label className="block">작업
          <select className={field} aria-label="필드 작업" value={draft.existing}
            onChange={e=>change({existing:Number(e.target.value)})}>
            <option value="-1">새 필드 삽입</option>
            <optgroup label="기존 결과 갱신">{source.existing.map((item,i)=>
              <option key={i} value={i}>{item.at+1}문단 · {item.instruction} · {item.previous.slice(0,28)}</option>)}</optgroup>
          </select>
        </label>}
        {!current&&<>
          <label className="block">필드 종류
            <select className={field} aria-label="필드 종류" value={k}
              onChange={e=>change({code:defaults(e.target.value as AutoKind)})}>
              {autoKinds.map(id=><option key={id} value={id} data-command={autoFields[id][1]}>{autoFields[id][0]} · {id}</option>)}
            </select>
          </label>
          {(k==="DOCPROPERTY"||k==="STYLEREF")&&<label className="block">{k==="DOCPROPERTY"?"사용자 속성":"제목 스타일"}
            <select className={field} aria-label={k==="DOCPROPERTY"?"사용자 속성":"제목 스타일"} value={code.input}
              onChange={e=>edit({input:e.target.value})}>
              {!choices.length&&<option value="">선택 가능한 항목 없음</option>}
              {choices.map((name,i)=><option key={i} value={name}>{name}</option>)}
            </select>
          </label>}
          {k==="IF"&&<>
            <div className="flex items-end gap-2">
              <div className="min-w-0 flex-1">{input("left","왼쪽 값")}</div>
              <label className="block">비교
                <select className={field} aria-label="비교 연산" value={code.op}
                  onChange={e=>edit({op:e.target.value as Operator})}>
                  {operators.map(op=><option key={op}>{op}</option>)}
                </select>
              </label>
              <div className="min-w-0 flex-1">{input("right","오른쪽 값")}</div>
            </div>
            <div className="grid grid-cols-2 gap-2">{input("yes","참일 때")}{input("no","거짓일 때")}</div>
          </>}
          {k==="SEQ"&&input("input","순번 이름")}
          {(k==="SEQ"||k==="LISTNUM")&&input("start","시작 번호")}
          {k==="QUOTE"&&input("input","표시할 텍스트")}
          {k==="HYPERLINK"&&input("input","링크 주소","https://example.org")}
          {k==="FORMULA"?<>
            <label className="block">대상 표
              <select className={field} aria-label="대상 표" value={draft.table}
                onChange={e=>change({table:Number(e.target.value),target:""})}>
                {source.tables.map((name,i)=><option key={i} value={i}>{name}</option>)}
                {!source.tables.length&&<option value="0">본문 표 없음</option>}
              </select>
            </label>
            <label className="block">결과 셀
              <input className={field} placeholder="B4" value={draft.target} onChange={e=>change({target:e.target.value})}/>
            </label>
            <label className="block">표 수식
              <input className={field} value={draft.formula} onChange={e=>change({formula:e.target.value})}/>
            </label>
            <p className="text-xs text-slate-600">SUM, AVERAGE를 지원합니다. 같은 표의 기존 수식도 다시 계산합니다.</p>
          </>:<label className="block">삽입 문단 끝
            <select className={field} aria-label="삽입 문단 끝" value={draft.at} onChange={e=>change({at:Number(e.target.value)})}>
              {source.paragraphs.map((label,i)=><option key={i} value={i}>{label}</option>)}
            </select>
          </label>}
        </>}
        {k==="NUMCHARS"&&<p className="text-xs text-slate-600">공백을 제외한 문자 수입니다.</p>}
        <div className="space-y-2 break-all rounded-lg bg-slate-50 p-3" aria-live="polite">
          {current&&<p className="max-h-20 overflow-y-auto text-xs text-slate-600">기존 결과 · {current.previous||"빈 값"}</p>}
          {result&&<>
            <p className="text-xs text-slate-600">필드 코드</p>
            <code className="block text-sm text-blue-900">{result.instruction}</code>
            <p className="border-t border-slate-200 pt-2 text-xs text-slate-600">저장할 결과</p>
            <p className="max-h-28 overflow-y-auto whitespace-pre-wrap font-semibold">{result.value||
              "기록된 값이 없어 빈 필드로 저장합니다."}</p>
          </>}
          {(problem||error)&&<p role="alert" className="text-red-700">{error||problem}</p>}
        </div>
        <p className="text-xs text-slate-600">현재 원본은 유지하고 계산 결과를 사본에 저장합니다.</p>
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!result} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">자동 필드 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
