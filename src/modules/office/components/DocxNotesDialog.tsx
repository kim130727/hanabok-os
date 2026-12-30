import {useEffect,useRef,useState,type ReactNode} from "react";
import {Settings2,X} from "lucide-react";
import {keys,kinds,separators,validate,type Draft,type Kind,type Line} from "../adapters/office/docxNotes";
import type {NoteSource} from "../adapters/office/docxNotesXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";
const button="rounded-md border border-slate-300 px-3 py-2";
type Render=(bytes:Uint8Array,page:number,ready:(count:number)=>void,fail:(message:string)=>void)=>ReactNode;

export function DocxNotesDialog({source,close,save,render}:{
  source:NoteSource;close:()=>void;save:(bytes:Uint8Array)=>void;render:Render;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [d,update]=useState(source.data[source.available[0]]!.draft);
  const [error,fail]=useState("");
  const [preview,show]=useState<ReturnType<NoteSource["preview"]>>();
  const [pages,ready]=useState(0);
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector("select")?.focus();
    return ()=>dialog.close();
  },[]);
  function change(patch:Partial<Draft>) {fail("");show(undefined);ready(0);update({...d,...patch});}
  const kind=d.kind,foot=kind==="footnote",data=source.data[kind]!;
  const current=data.refs.find(r=>r.id===d.ref);
  let problem="";
  try {validate(d);} catch(err) {problem=(err as Error).message;}
  function apply(view:boolean) {
    if (problem) return;
    try {
      if (view) show(source.preview(d));
      else save(source.save(d));
    } catch(err) {fail((err as Error).message);}
  }
  return <dialog ref={ref} aria-label="각주와 미주" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[46rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30"
    style={preview?{width:"60rem"}:undefined}>
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{e.preventDefault();apply(false);}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">각주와 미주</h2>
        <button type="button" aria-label="주석 설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      {preview?<section className="flex min-h-0 flex-col" aria-label="재조판 미리보기">
        <div className="bg-slate-50 px-4 py-2" role="status">{pages?"재조판 결과 · "+pages+"쪽":"사본을 다시 조판하고 있습니다."}
          {preview.continued&&" · 긴 각주의 이어지는 부분은 미리보기에서 다음 쪽 본문에 배치합니다."}</div>
        <div className="min-h-0 h-[66dvh] overflow-hidden">
          {render(preview.bytes,Number(current?.page)||1,ready,message=>{show(undefined);fail(message);})}
        </div>
      </section>:<div className="flex min-h-0 flex-wrap gap-5 overflow-y-auto p-4">
        <section className="min-w-0 flex-1 basis-64 space-y-3">
          <div className="flex gap-3">
            <label className="min-w-0 flex-1">주석 종류
              <select className={field} aria-label="주석 종류" value={kind}
                onChange={e=>change(source.data[e.target.value as Kind]!.draft)}>
                {source.available.map(k=><option key={k} value={k}>{kinds[k]} · {source.data[k]!.count}개</option>)}
              </select>
            </label>
            <label className="min-w-0 flex-1">시작 번호
              <input className={field} inputMode="numeric" data-command={foot?"docx.575":"docx.577"}
                placeholder={data.start+" (기본)"} value={d.start} onChange={e=>change({start:e.target.value})}/>
            </label>
          </div>
          <h3 className="border-t border-slate-200 pt-3 font-semibold">구분선과 안내</h3>
          {keys(kind).map(key=>{
            const line=d[key],label=separators[key];
            return <div key={key}>
              <label className="block">{label}
                <select aria-label={label} className={field} value={line.mode}
                  data-command={!foot?"docx.578":key==="separator"?"docx.571":key==="continuationSeparator"?"docx.572":"docx.573"}
                  onChange={e=>change({[key]:{...line,mode:e.target.value as Line["mode"]}})}>
                  <option value="keep">기존 유지{line.value?" · "+line.value.slice(0,20):""}</option>
                  {key!=="continuationNotice"&&<option value="native">기본 선</option>}
                  <option value="text">문구 지정</option>
                  <option value="none">표시 안 함</option>
                </select>
              </label>
              {line.mode==="text"&&<input className={field} aria-label={label+" 문구"} maxLength={120} placeholder={label+" 문구"}
                value={line.value} onChange={e=>change({[key]:{...line,value:e.target.value}})}/>}
            </div>;
          })}
        </section>
        <section className="min-w-0 flex-1 basis-64 space-y-3">
          <label className="block">본문 참조
            <select className={field} aria-label="본문 참조" value={d.ref} disabled={!data.refs.length}
              onChange={e=>change({ref:e.target.value,align:"",mark:"keep",symbol:""})}>
              {!data.refs.length&&<option value="">편집 가능한 참조 없음</option>}
              {data.refs.map((r,i)=><option key={i} value={r.id}>{r.page}쪽 · {r.label||kinds[kind]}</option>)}
            </select>
          </label>
          <label className="block">참조 위치
            <select className={field} aria-label="참조 위치" data-command="docx.574" value={d.align} disabled={!current}
              onChange={e=>change({align:e.target.value as Draft["align"]})}>
              <option value="">기존 유지{current?.align==="superscript"?" · 위첨자":""}</option>
              <option value="superscript">위첨자</option><option value="baseline">기준선</option>
            </select>
          </label>
          {foot&&<>
            <label className="block">각주 기호
              <select className={field} aria-label="각주 기호" data-command="docx.576" value={d.mark} disabled={!current}
                onChange={e=>change({mark:e.target.value as Draft["mark"]})}>
                <option value="keep">기존 유지{current?.symbol?" · "+current.symbol:""}</option>
                <option value="auto">자동 번호</option><option value="custom">사용자 기호</option>
              </select>
            </label>
            {d.mark==="custom"&&<input className={field} aria-label="사용자 기호" placeholder="예) ※" value={d.symbol}
              onChange={e=>change({symbol:e.target.value})}/>}
            <label className="block">긴 각주 문단
              <select className={field} aria-label="긴 각주 문단" data-command="docx.579" value={d.split}
                onChange={e=>change({split:e.target.value as Draft["split"]})}>
                <option value="">기존 유지</option><option value="allow">쪽 사이 분할 허용</option><option value="keep">한 쪽에 유지</option>
              </select>
            </label>
            <label className="block">각주 배치
              <select className={field} aria-label="각주 배치" value={d.position}
                onChange={e=>change({position:e.target.value as Draft["position"]})}>
                <option value="">기존 유지 · {data.position==="pageBottom"?"쪽 아래":"본문 아래"}</option>
                <option value="pageBottom">쪽 아래</option><option value="beneathText">본문 아래</option>
              </select>
            </label>
          </>}
          <p className="text-xs text-slate-600">선택한 종류의 주석에 적용합니다. 참조 위치와 기호는 선택한 참조만 바뀝니다. 종류를 바꾸면 입력값이 초기화됩니다.</p>
        </section>
      </div>}
      {(error||problem)&&<p role="alert" className="px-4 py-2 text-red-700">{error||problem}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        {preview?<button type="button" className={button} onClick={()=>{show(undefined);ready(0);}}>설정으로</button>:
          <button type="button" className={button+" mr-auto"} disabled={!!problem} data-command="docx.580" onClick={()=>apply(true)}>재조판 보기</button>}
        <button type="button" className={button} onClick={close}>취소</button>
        <button type="submit" disabled={!!problem} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
