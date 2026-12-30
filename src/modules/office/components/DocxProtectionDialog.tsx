import {useEffect,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {modes,protectionLabel,type Mode} from "../adapters/office/docxProtection";
import type {ProtectionSource,ProtectionRequest} from "../adapters/office/docxProtectionXml";

export {protectionLabel};
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";
const check="flex items-center gap-2";

export function DocxProtectionDialog({source,close,save,comments}:{
  source:ProtectionSource;close:()=>void;save:(bytes:Uint8Array)=>void;comments:()=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const {state,access,fields}=source;
  const [mode,choose]=useState<Mode>("readOnly");
  const [format,restrict]=useState(false);
  const [region,permit]=useState(-1);
  const [at,select]=useState(0);
  const [value,change]=useState(fields[0]?.value??"");
  const [author,sign]=useState("");
  const [release,confirm]=useState(false);
  const [error,fail]=useState("");
  const edit=access.plain||access.tracked||access.form||access.region;
  useEffect(()=>{
    const pane=ref.current!;
    pane.showModal();
    pane.querySelector<HTMLElement>(":scope > section :is(select,input,button)")?.focus();
    return ()=>pane.close();
  },[]);
  function apply(request:ProtectionRequest) {
    try {save(source.save(request));} catch(e) {fail((e as Error).message);}
  }
  return <dialog ref={ref} aria-label="문서 보호" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[29rem] max-w-[96vw] max-h-[94dvh] overflow-y-auto rounded-xl bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/20">
    <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
      <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">문서 보호</h2>
      <button aria-label="문서 보호 닫기" onClick={close}><X size={18}/></button>
    </header>
    <section className="space-y-4 p-4">
      {access.apply?<><label className="block">보호 방식
        <select aria-label="보호 방식" className={field} value={mode} onChange={e=>{choose(e.target.value as Mode);permit(-1);fail("");}}>
          <option data-command="docx.622" value="readOnly">{modes.readOnly}</option>
          <option data-command="docx.623" value="comments">{modes.comments}</option>
          <option data-command="docx.624" value="trackedChanges">{modes.trackedChanges}</option>
          <option data-command="docx.625" value="forms">{modes.forms}</option>
          <option value="none">서식만 제한</option>
        </select>
      </label>
      <label className={check}><input type="checkbox" data-command="docx.621" checked={mode==="none"||format}
        disabled={mode==="none"} onChange={e=>restrict(e.target.checked)}/>서식 변경 제한</label>
      {mode==="readOnly"&&!state.tracking&&<label className="block">편집 허용 영역
        <select aria-label="편집 허용 영역" data-command="docx.626" className={field} value={region} onChange={e=>permit(Number(e.target.value))}>
          <option value="-1">없음</option>
          {fields.map((f,i)=><option value={i} key={i}>{f.label}</option>)}
        </select>
        {region>=0&&<span className="mt-1 block text-xs text-amber-800">모든 편집자에게 이 문단의 내용 변경을 허용합니다.</span>}
      </label>}
      <p className="rounded-md bg-amber-50 p-3 text-amber-950">암호 없이 편집 제한을 적용합니다. 편집 권한이 있는 사용자는 확인 후 해제할 수 있습니다.</p>
      </>:<>
        <p className="rounded-md bg-amber-50 p-3 font-medium text-amber-950">
          {state.active?protectionLabel(state):"기존 설정과 편집 권한을 확인하세요."}
        </p>
        {access.comment&&<button className="font-medium text-blue-700" onClick={comments}>댓글 관리 열기</button>}
        {edit&&!fields.length&&<p>변경할 수 있는 단순 문단이나 텍스트 양식이 없습니다.</p>}
        {edit&&!!fields.length&&<fieldset disabled={release} className="min-w-0 space-y-3">
          <label className="block">변경 대상
            <select aria-label="변경 대상" className={field} value={at} onChange={e=>{
              const index=Number(e.target.value);select(index);change(fields[index].value);fail("");
            }}>
              {fields.map((f,i)=><option value={i} key={i}>{f.label}</option>)}
            </select>
          </label>
          {access.tracked&&<label className="block">변경 작성자
            <input className={field} maxLength={80} value={author} onChange={e=>sign(e.target.value)}/>
          </label>}
          <label className="block">변경할 내용
            <input className={field} value={value} maxLength={32767} onChange={e=>change(e.target.value)}/>
          </label>
        </fieldset>}
        {access.release?<div className="space-y-2 border-t border-slate-200 pt-3">
          <label className={check}><input data-command="docx.629" type="checkbox" checked={release}
            onChange={e=>{confirm(e.target.checked);fail("");}}/>보호 해제에 동의합니다</label>
          {release&&<p className="text-amber-800">편집 제한과 허용 영역을 해제합니다. 입력 중인 변경은 포함하지 않습니다. 기존 변경 추적 설정은 유지합니다.</p>}
        </div>:<p>이 문서에서는 보호 설정을 변경할 수 없습니다.</p>}
      </>}
      <div className="space-y-1 rounded-md bg-slate-50 p-3 text-xs leading-5" data-command="docx.630">
        <strong>보호된 문서의 복사 정책</strong>
        <p>본문 복사·잘라내기와 MD·TXT 내보내기를 제한합니다. 원본 다운로드와 인쇄는 가능합니다.</p>
        <p>저장하면 새 사본이 생성됩니다. 원본은 그대로 유지됩니다.</p>
      </div>
      {error&&<p className="text-red-700" role="alert">{error}</p>}
    </section>
    <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
      <button className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>닫기</button>
      {access.apply?<button className="rounded-md bg-blue-700 px-3 py-2 text-white"
        onClick={()=>apply({kind:"apply",mode,format,at:region})}>보호 사본 저장</button>:
      release?<button className="rounded-md bg-amber-800 px-3 py-2 text-white"
        onClick={()=>apply({kind:"release",confirmed:release})}>보호 해제 사본 저장</button>:
      edit&&fields.length>0&&<button className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40"
        disabled={fields[at].value===value||access.tracked&&!author.trim()}
        onClick={()=>apply({kind:"change",at,value,author})}>보호 유지 사본 저장</button>}
    </footer>
  </dialog>;
}
