import {useEffect,useRef,useState} from "react";
import {ListTree,X} from "lucide-react";
import {locales,type Draft,type Locale} from "../adapters/office/docxIndex";
import type {IndexSource} from "../adapters/office/docxIndexXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";

export function DocxIndexDialog({source,close,save}:{
  source:IndexSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [d,update]=useState(source.draft);
  const [kind,pick]=useState("page");
  const [error,fail]=useState("");
  useEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    dialog.querySelector("select")?.focus();
    return ()=>dialog.close();
  },[]);
  function change(patch:Partial<Draft>) {fail("");update({...d,...patch});}
  const build=d.mode==="index"||d.mode==="mark"&&d.include;
  const action=source.existing?"색인 새로고침":"색인 생성";
  let preview:ReturnType<IndexSource["preview"]>|undefined,problem="";
  try {
    if (d.mode==="mark"&&kind==="see"&&!d.see.trim()) throw Error("참조 문구를 입력하세요.");
    if (d.mode==="mark"&&kind==="range"&&!d.bookmark) throw Error("본문에 설정한 범위 책갈피를 선택하세요.");
    preview=source.preview(d);
  } catch(err) {problem=(err as Error).message;}
  return <dialog ref={ref} aria-label="색인과 참고문헌" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[44rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (!preview) return;
      try {save(source.save(d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <ListTree size={18}/><h2 className="flex-1 text-base font-semibold">색인과 참고문헌</h2>
        <button type="button" aria-label="색인 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="flex min-h-0 flex-wrap gap-4 overflow-y-auto p-4">
        <section className="min-w-0 flex-1 basis-72 space-y-3">
          <label className="block">작업
            <select aria-label="작업" className={field} value={d.mode}
              onChange={e=>change({mode:e.target.value as Draft["mode"]})}>
              <option value="mark" data-command="docx.561">색인 항목 표시</option>
              <option value="index" data-command={source.existing?"docx.568":"docx.567"}>{action}</option>
              <option value="cite" data-command="docx.569">인용 원본 연결</option>
            </select>
          </label>
          {d.mode!=="index"&&<label className="block">삽입할 문단 끝
            <select aria-label="삽입할 문단 끝" className={field} value={d.at} onChange={e=>change({at:Number(e.target.value)})}>
              {source.paragraphs.map((p,i)=><option key={i} value={i}>{p}</option>)}
            </select>
          </label>}
          {d.mode==="cite"?<label className="block">문서의 인용 원본
            <select aria-label="문서의 인용 원본" className={field} value={d.source} disabled={!source.refs.size}
              onChange={e=>change({source:e.target.value})}>
              {[...source.refs].map(([id,name])=><option key={id} value={id}>{name} · {id}</option>)}
            </select>
          </label>:<>
            {d.mode==="mark"&&<>
              <div className="flex gap-2">
                <label className="min-w-0 flex-1">기본 항목
                  <input className={field} value={d.main} maxLength={160} onChange={e=>change({main:e.target.value})}/>
                </label>
                <label className="min-w-0 flex-1">하위 항목
                  <input data-command="docx.562" className={field} value={d.sub} maxLength={160} onChange={e=>change({sub:e.target.value})}/>
                </label>
              </div>
              <label className="block">참조 방식
                <select className={field} aria-label="참조 방식" value={kind}
                  onChange={e=>{pick(e.target.value);change({see:"",bookmark:""});}}>
                  <option value="page">현재 쪽</option>
                  <option value="see" data-command="docx.563">교차 참조</option>
                  <option value="range" data-command="docx.564">페이지 범위</option>
                </select>
              </label>
              {kind==="see"&&<label className="block">참조 문구
                <input className={field} maxLength={160} placeholder="예) 문서 편집 참조" value={d.see} onChange={e=>change({see:e.target.value})}/>
              </label>}
              {kind==="range"&&<label className="block">범위 책갈피
                <select className={field} aria-label="범위 책갈피" value={d.bookmark} onChange={e=>change({bookmark:e.target.value})}>
                  <option value="">{source.bookmarks.size?"책갈피 선택":"본문 책갈피 없음"}</option>
                  {[...source.bookmarks].map(([name,page])=><option key={name} value={name}>{name} · {page}쪽</option>)}
                </select>
              </label>}
              <label className="flex items-center gap-2 border-t border-slate-200 pt-3">
                <input type="checkbox" checked={d.include} onChange={e=>change({include:e.target.checked})}/>{action} 함께 실행
              </label>
            </>}
            {build&&<>
              <label className="block">정렬 언어
                <select data-command="docx.566" aria-label="정렬 언어" className={field} value={d.locale}
                  onChange={e=>change({locale:e.target.value as Locale})}>
                  {Object.entries(locales).map(([id,l])=><option key={id} value={id}>{l.name}</option>)}
                </select>
              </label>
              <label className="flex items-center gap-2">
                <input type="checkbox" data-command="docx.565" checked={d.heads} onChange={e=>change({heads:e.target.checked})}/>
                첫 글자별 구분 제목
              </label>
            </>}
          </>}
        </section>
        <section className="min-w-0 flex-1 basis-64 space-y-3 break-words">
          <h3 className="font-semibold">{d.mode==="cite"?"인용":build?"색인":"항목"} 미리보기</h3>
          {preview&&<div aria-label="결과 미리보기" className="max-h-64 space-y-1 overflow-auto rounded-md border border-slate-200 p-3">
            {preview.rows.map((r,i)=><div key={i} className={r.level===2?"pl-4":r.level?"":"font-bold text-blue-800"}>
              {r.label}　{r.refs}
            </div>)}
            {preview.value}
            {preview.code&&<div className="text-xs text-slate-600">{preview.code}</div>}
          </div>}
          {d.mode==="cite"?<p className="text-xs text-slate-600">문서에 저장된 원본을 연결합니다. 기존 참고문헌 목록은 유지됩니다.</p>:
            <p className="text-xs text-slate-600">기존 표시 {source.count}개. {build&&(source.existing?"기존 색인을 같은 위치에서 갱신합니다.":"문서 끝에 색인을 추가합니다.")}
              {build&&" 현재 배치에서 확인할 수 없는 쪽은 ?로 표시합니다. Word에서 쪽번호를 갱신하세요."}</p>}
          {(error||problem)&&<p role="alert" className="text-red-700">{error||problem}</p>}
        </section>
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-3">
        <button type="button" className="rounded-md border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" disabled={!preview} className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40">사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
