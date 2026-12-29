import {useEffect,useRef,useState} from "react";
import type {scriptFontSource} from "../adapters/office/scriptFontCopy";
import {metrics,metricKeys,languages,languageKeys,emptyFields,convertWidth,previewMetrics,type Width} from "../adapters/office/docxTypography";

export function TypographyDialog({source,close,save}:{
  source:ReturnType<typeof scriptFontSource>;
  close:()=>void;
  save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [fields,setFields]=useState(emptyFields);
  const [clear,setClear]=useState(false);
  const [width,setWidth]=useState<Width>("keep");
  const [error,fail]=useState("");
  useEffect(()=>{
    const node=dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);
  const {current,points,createCopy}=source.typography;
  const changed=clear || width!=="keep" || Object.values(fields).some(v=>v.trim());
  const preview=previewMetrics(fields,current,points,clear);
  const field="mt-1 block min-w-0 w-full border border-slate-300 rounded px-2 py-1.5 bg-white text-sm disabled:bg-slate-100";
  const sample=convertWidth(Array.from(source.text).slice(0,100).join(""),clear?"keep":width);
  return <dialog ref={dialog} onCancel={close} onKeyDown={e=>e.stopPropagation()} aria-label="고급 문자 조판"
    className="m-auto w-[34rem] max-w-[94vw] max-h-[92vh] overflow-auto rounded-xl border border-slate-200 bg-white p-5 text-sm text-slate-800 shadow-xl backdrop:bg-slate-900/30">
    <form onSubmit={e=>{
      e.preventDefault();
      if (!changed) return;
      try { save(createCopy({fields,width,clear})); }
      catch(err) { fail(err instanceof Error?err.message:"문자 조판을 적용하지 못했습니다."); }
    }} onChange={()=>fail("")}>
      <h2 className="text-base font-semibold text-blue-950">고급 문자 조판</h2>
      <p className="mt-1 truncate text-slate-600">{source.atCaret?"커서의 서식 구간":"선택한 글자"} · {source.text}</p>
      <fieldset disabled={clear} className="min-w-0">
        <div className="mt-4 grid grid-cols-2 gap-3">
          {metricKeys.map(key=>{
            const {label,unit,step,min,max,ids}=metrics[key];
            const second=key==="position" ? Number(fields[key])<0 : Number(fields[key])>(key==="w"?100:0);
            const command=second && ids.length===2 ? ids[1] : ids[0];
            return <label key={key}>{label} ({unit})
              <input type="number" min={min} max={max} step={step} data-command={command} aria-label={label}
                className={field} placeholder={clear?"상속":current[key]||"상속"} value={clear?"":fields[key]}
                onChange={e=>setFields({...fields,[key]:e.target.value})}/>
            </label>;
          })}
        </div>
        <p className="mt-2 text-xs text-slate-600">음수는 자간을 좁히거나 글자를 내립니다. 커닝은 0으로 끕니다.</p>
        <div className="mt-3 grid grid-cols-3 gap-2" data-command="docx.308">
          {languageKeys.map((key,i)=><label key={key}>{languages[key]}
            <input className={field} value={clear?"":fields[key]} maxLength={84}
              placeholder={clear?"상속":current[key]||["en-US","ko-KR","ar-SA"][i]}
              onChange={e=>setFields({...fields,[key]:e.target.value})}/>
          </label>)}
        </div>
        <label className="mt-3 block">문자 폭 변환
          <select className={field} aria-label="문자 폭 변환" data-command="docx.309" value={clear?"keep":width}
            onChange={e=>setWidth(e.target.value as Width)}>
            <option value="keep">원문 유지</option><option value="full">전각 문자로 변환</option>
            <option value="half">반각 문자로 변환</option>
          </select>
        </label>
      </fieldset>
      {!clear && width!=="keep" && <p className="mt-1 text-xs text-amber-800">사본의 영문·숫자·ASCII 기호와 공백 문자가 바뀝니다.</p>}
      <label className="my-3 flex items-center gap-2">
        <input type="checkbox" data-command="docx.310" checked={clear} onChange={e=>setClear(e.target.checked)}/>
        고급 문자 서식 지우기
      </label>
      <div className="rounded border border-slate-200 bg-slate-50 p-3">
        <div className="text-xs text-slate-600">미리보기 · {points}pt · 점선은 기준선</div>
        <div className="overflow-auto whitespace-pre" style={{paddingBlock:Math.max(12,Math.abs(preview.offset)+2)+"pt"}}>
          <span data-reference="baseline" aria-hidden="true" style={{display:"inline-block",width:"100%",marginRight:"-100%",borderTop:"1px dashed #94a3b8",verticalAlign:"baseline"}}/>
          <span data-preview="typography" className="inline-block" style={{
            fontSize:points+"pt",letterSpacing:preview.spacing+"pt",fontKerning:preview.kerning,
            transformOrigin:"left center",transform:"translateY("+preview.offset+"pt) scaleX("+preview.scale+")",
          }}>{sample}</span>
        </div>
      </div>
      <p className="mt-3 text-xs text-slate-600">{clear?"자간·커닝·장평·기준선·언어의 직접 지정만 지웁니다.":"빈칸은 기존 값을 유지합니다. 설정은 사본에만 적용됩니다."}</p>
      {error && <p role="alert" className="mt-2 text-red-700">{error}</p>}
      <div className="mt-4 flex justify-end gap-2">
        <button type="button" className="rounded border px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!changed} className="rounded bg-blue-800 px-3 py-2 text-white disabled:opacity-50">조판 적용 사본 저장</button>
      </div>
    </form>
  </dialog>;
}
