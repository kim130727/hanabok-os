import {useEffect,useRef,useState} from "react";
import {ListOrdered,X} from "lucide-react";
import type {ListSource} from "../adapters/office/docxListXml";
import {checkPng,levelKey,maxPictureBytes,numberPattern,previewLevel,validateLevel,type ListEdit} from "../adapters/office/docxListLevels";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
const secondary="rounded border border-slate-300 bg-white px-3 py-1.5 hover:bg-slate-50 disabled:opacity-50";
const formats=[["decimal","숫자"],["legal","다단계 법률 번호"],["symbol","사용자 기호"],["picture","그림 글머리"]];

function Picture({data}:{data:Uint8Array}) {
  const [src,set]=useState("");
  useEffect(()=>{
    const url=URL.createObjectURL(new Blob([new Uint8Array(data)],{type:"image/png"}));
    set(url);
    return ()=>URL.revokeObjectURL(url);
  },[data]);
  return src?<img src={src} className="h-5 w-5 object-contain" alt="선택한 그림 글머리"/>:null;
}

export function DocxListDialog({source,close,save}:{
  source:ListSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [level,select]=useState(source.initial);
  const [edits,change]=useState(new Map<string,ListEdit>());
  const [error,fail]=useState("");
  const [reading,load]=useState(false);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const {id,depth}=level;
  const key=levelKey(level);
  const edit=edits.get(key)??{};
  const group=source.levels.filter(l=>l.id===id);
  const ids=Array.from(new Set(source.levels.map(l=>l.id)));
  const starts:string[]=[];
  for (const l of group) starts[l.depth]=edits.get(levelKey(l))?.start??l.start;
  const mode=edit.mode??"";
  const numbered=mode?mode==="legal"||mode==="decimal":!level.picture && !["bullet","none"].includes(level.format);
  const {prefix,suffix}=numberPattern(level,edit);
  const preview=previewLevel(level,edit,starts);
  const invalid=validateLevel(level,edit);
  const current=level.picture?"그림":level.format==="bullet"?"기호":level.legal?"법률 번호":"번호";
  function update(patch:ListEdit) {
    fail("");
    change(new Map(edits).set(key,{...edit,...patch}));
  }
  function switchMode(next:ListEdit["mode"]) {
    const bullet=next==="picture" || next==="symbol" || (!next && level.format==="bullet");
    update({mode:next,...(bullet?{start:undefined,restart:undefined}:{}),prefix:undefined,suffix:undefined,symbol:next==="symbol"?"◆":undefined,picture:undefined});
  }
  function setLevel(next:typeof level) {
    fail("");
    select(next);
  }
  async function upload(file:File) {
    load(true);
    try {
      if (file.size>maxPictureBytes) throw Error("512KB 이하의 PNG를 선택하세요.");
      const bytes=new Uint8Array(await file.arrayBuffer());
      checkPng(bytes);
      const bitmap=await createImageBitmap(file);
      bitmap.close();
      update({picture:bytes});
    } catch {
      update({picture:undefined});
      fail("1024px × 1024px 이내, 512KB 이하의 올바른 PNG를 선택하세요.");
    } finally {load(false);}
  }
  return <dialog ref={dialog} aria-label="고급 목록 번호" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[33rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (reading || invalid || !edits.size) return;
      for (const l of source.levels) {
        const draft=edits.get(levelKey(l));
        if (draft && validateLevel(l,draft)) { setLevel(l); return; }
      }
      try { save(source.createCopy(edits)); } catch (err) { fail(err instanceof Error?err.message:"목록을 저장하지 못했습니다."); }
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <ListOrdered size={20}/><h2 className="flex-1 text-base font-semibold">고급 목록 번호</h2>
        <button type="button" aria-label="닫기" onClick={close}><X size={18}/></button>
      </header>
      <fieldset disabled={reading} className="min-h-0 min-w-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-2 gap-3">
          <label className="min-w-0">목록
            <select className={field} aria-label="대상 목록" value={id} onChange={e=>{
              const targets=source.levels.filter(l=>l.id===e.target.value);
              setLevel(targets.find(l=>l.count)??targets[0]);
            }}>{ids.map(n=><option key={n} value={n}>목록 {n}</option>)}</select>
          </label>
          <label>수준
            <select className={field} aria-label="목록 수준" value={depth}
              onChange={e=>setLevel(group.find(l=>l.depth===Number(e.target.value))!)}>
              {group.map(l=><option key={l.depth} value={l.depth}>{l.depth+1}수준 · 본문 {l.count}개{edits.has(levelKey(l))?" *":""}</option>)}
            </select>
          </label>
        </div>
        <div className="rounded-lg border border-blue-100 bg-blue-50 p-3">
          <div className="text-xs font-medium text-blue-800">시작 번호 예시 · 같은 목록의 해당 수준 전체에 적용</div>
          <div className="mt-2 flex items-center gap-3" aria-live="polite">
            <strong className="max-w-[55%] break-all text-base text-blue-950">{mode==="picture" && edit.picture?
              <Picture data={edit.picture}/>:preview}</strong>
            <span className="truncate">{level.sample||"목록 항목"}</span>
          </div>
        </div>
        <label className="block">번호 형식
          <select className={field} aria-label="번호 형식" value={mode} onChange={e=>switchMode((e.target.value||undefined) as ListEdit["mode"])}>
            <option value="">현재 형식 유지 · {current}</option>
            {formats.map(([value,label],i)=><option key={value} value={value}
              data-command={["","docx.334","docx.336","docx.335"][i]}>{label}</option>)}
          </select>
        </label>
        {mode==="symbol" && <label className="block">글머리 기호
          <input className={field} value={edit.symbol} onChange={e=>update({symbol:e.target.value})}/>
        </label>}
        {mode==="picture" && <label className="block">그림 선택 (PNG, 512KB 이하)
          <input key={key} className={field} aria-label="그림 선택" type="file" accept="image/png" onChange={e=>{
            const file=e.target.files?.[0];
            if (file) void upload(file);
          }}/>
        </label>}
        {numbered && <>
          <div className="grid grid-cols-2 gap-3">
            <label>시작 번호
              <input className={field} data-command="docx.332" type="number" step="1" min="0" max="999999999"
                value={edit.start??level.start} onChange={e=>update({start:e.target.value})}/>
            </label>
            <button className={secondary+" self-end"} type="button" data-command="docx.331"
              onClick={()=>update({start:"1"})}>1부터 시작</button>
          </div>
          {depth>0 && <label className="block">다시 시작할 기준
            <select className={field} aria-label="다시 시작할 기준" data-command="docx.333"
              value={edit.restart??level.restart} onChange={e=>update({restart:e.target.value})}>
              <option value="0">계속 이어서</option>
              {group.filter(l=>l.depth<depth).map(l=><option key={l.depth} value={l.depth+1}>{l.depth+1}수준 변경 시</option>)}
            </select>
          </label>}
          <div className="grid grid-cols-2 gap-3">
            <label>번호 접두사<input className={field} data-command="docx.337" value={edit.prefix??prefix}
              maxLength={32} onChange={e=>update({prefix:e.target.value})}/></label>
            <label>번호 접미사<input className={field} data-command="docx.338" value={edit.suffix??suffix}
              maxLength={32} onChange={e=>update({suffix:e.target.value})}/></label>
          </div>
        </>}
        <div className="grid grid-cols-2 gap-3">
          <label>번호 정렬
            <select className={field} data-command="docx.339" aria-label="번호 정렬" value={edit.align??level.align}
              onChange={e=>update({align:e.target.value})}>
              <option value="left">왼쪽</option><option value="center">가운데</option><option value="right">오른쪽</option>
              {!["left","right","center"].includes(level.align) && <option value={level.align}>기존 정렬</option>}
            </select>
          </label>
          <label>텍스트 탭 (pt)
            <input className={field} aria-label="텍스트 탭" data-command="docx.340" type="number" min="0" max="1584" step="0.05"
              value={edit.tab??level.tab} placeholder="기존 위치 유지" onChange={e=>update({tab:e.target.value||undefined})}/>
          </label>
        </div>
      </fieldset>
      {(error||invalid) && <p role="alert" className="px-5 pb-2 text-sm text-red-700">{error||invalid}</p>}
      <footer className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-4">
        <button className={secondary+" mr-auto"} type="button" disabled={!edits.has(key)||reading} onClick={()=>{
          const copy=new Map(edits);
          copy.delete(key);
          change(copy);
          fail("");
        }}>수준 초기화</button>
        <button className={secondary} type="button" onClick={close}>취소</button>
        <button className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50" type="submit"
          disabled={reading||!!invalid||!edits.size}>목록 적용 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
