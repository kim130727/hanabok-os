import {useEffect,useId,useRef,useState} from "react";
import {scripts,type FontChoice,type FontSettings} from "../adapters/office/docxScriptFonts";
import type {scriptFontSource} from "../adapters/office/scriptFontCopy";

export function ScriptFontDialog({source,close,save}:{
  source:ReturnType<typeof scriptFontSource>;
  close:()=>void;
  save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const list=useId();
  const keep:FontChoice={mode:"keep",name:""};
  const [values,set]=useState<FontSettings>({ascii:keep,hAnsi:keep,eastAsia:keep,cs:keep,size:"",bold:"",italic:""});
  const [error,fail]=useState("");
  useEffect(()=>{
    const node=dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);
  const names=scripts.map((slot,i)=>{
    const choice=values[slot.key];
    if (choice.mode==="direct") return source.aliases.get(choice.name.trim())??choice.name;
    const key=choice.mode==="keep"?source.current[i]:choice.mode+slot.suffix;
    return source.themeNames.get(key)??key;
  });
  const changed=scripts.some(s=>values[s.key].mode!=="keep") || values.size || values.bold || values.italic;
  const field="min-w-0 w-full border border-slate-300 rounded px-2 py-1.5 bg-white text-sm";
  return <dialog ref={dialog} onCancel={close} onKeyDown={e=>e.stopPropagation()}
    aria-label="스크립트별 글꼴" className="m-auto w-[34rem] max-w-[94vw] max-h-[92vh] overflow-auto rounded-xl border border-slate-200 bg-white p-5 text-sm text-slate-800 shadow-xl backdrop:bg-slate-900/30">
    <form onSubmit={e=>{
      e.preventDefault();
      if (!changed) return;
      try { save(source.createCopy(values)); }
      catch (err) { fail(err instanceof Error?err.message:"글꼴을 적용하지 못했습니다."); }
    }}>
      <h2 className="text-base font-semibold text-blue-950">스크립트별 글꼴</h2>
      <p className="mt-1 truncate text-slate-600">{source.atCaret?"커서의 서식 구간":"선택한 글자"} · {source.text}</p>
      <datalist id={list} data-command="docx.300">
        {Array.from(new Set([...source.aliases.keys(),...source.aliases.values(),"Arial","Calibri","Times New Roman"])).map(f=><option key={f} value={f}/>)}
      </datalist>
      <div className="my-4 space-y-3">
        {scripts.map((slot,i)=>{
          const choice=values[slot.key];
          const update=(part:Partial<FontChoice>)=>set({...values,[slot.key]:{...choice,...part}});
          const direct=choice.mode==="direct";
          const name=names[i];
          return <div key={slot.key} className="grid grid-cols-[6rem_7rem_minmax(0,1fr)] max-[460px]:grid-cols-[1fr_1.3fr] items-center gap-2">
            <span className="font-medium">{slot.label}</span>
            <select className={field} data-command={slot.id} aria-label={slot.label+" 방식"} value={choice.mode}
              onChange={e=>update({mode:e.target.value as FontChoice["mode"]})}>
              <option value="keep">유지</option><option value="direct">직접 지정</option>
              <option data-command="docx.295" value="major">테마 제목</option>
              <option data-command="docx.296" value="minor">테마 본문</option>
            </select>
            <div className="min-w-0 max-[460px]:col-span-2">
              {direct?<input className={field} aria-label={slot.label+" 글꼴"} list={list} placeholder="글꼴 또는 별칭"
                required maxLength={65} value={choice.name} onChange={e=>update({name:e.target.value})}/>:
                <div className="truncate text-slate-600" title={name}>{name}</div>}
              {direct && name!==choice.name && <small className="text-blue-800">{name}</small>}
            </div>
          </div>;
        })}
      </div>
      <fieldset className="grid grid-cols-3 gap-2 border-t border-slate-200 pt-2">
        <legend className="pr-2 font-semibold">복합 문자</legend>
        <label>크기 (pt)
          <input className={field} type="number" data-command="docx.297" min="1" max="400" step="0.5"
            placeholder={source.complex[0]} value={values.size} onChange={e=>set({...values,size:e.target.value})}/>
        </label>
        {(["bold","italic"] as const).map((key,i)=><label key={key}>{i?"기울임":"굵게"}
          <select className={field} aria-label={i?"기울임":"굵게"} data-command={i?"docx.299":"docx.298"} value={values[key]}
            onChange={e=>set({...values,[key]:e.target.value})}>
            <option value="">유지 ({source.complex[i+1]})</option><option value="1">설정</option><option value="0">해제</option>
          </select>
        </label>)}
      </fieldset>
      <div className="mt-4 flex flex-wrap items-center justify-around gap-2 rounded bg-slate-50 p-3 text-lg" aria-label="글꼴 예시">
        {scripts.map(({key,sample},i)=>{
          const cs=key==="cs";
          const size=Number(values.size||source.complex[0].replace("pt",""));
          return <span key={key} dir={cs?"rtl":"ltr"} style={{
            fontFamily:JSON.stringify(names[i]),
            fontWeight:cs && (values.bold?values.bold==="1":source.complex[1]==="설정")?"bold":"normal",
            fontStyle:cs && (values.italic?values.italic==="1":source.complex[2]==="설정")?"italic":"normal",
            fontSize:cs && size>0?Math.min(32,Math.max(8,size))+"pt":undefined,
          }}>{sample}</span>;
        })}
      </div>
      <p className="mt-4 text-xs text-slate-600">설정은 내려받는 DOCX 사본에만 적용됩니다.</p>
      {error && <p role="alert">{error}</p>}
      <div className="mt-3 flex justify-end gap-2">
        <button type="button" className="rounded border px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!changed} className="rounded bg-blue-800 px-3 py-2 text-white disabled:opacity-50">글꼴 적용 사본 저장</button>
      </div>
    </form>
  </dialog>;
}
