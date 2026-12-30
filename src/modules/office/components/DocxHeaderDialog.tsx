import {useEffect,useMemo,useRef,useState} from "react";
import {Settings2,X} from "lucide-react";
import {actions,available,fields,initial,validateStory,type StoryDraft} from "../adapters/office/docxHeaderFooter";
import type {HeaderSource} from "../adapters/office/docxHeaderXml";
import {imageBytes,rasterPixels,safeLink} from "../adapters/office/inputSafety.js";

const field="mt-1 block w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const actionId={image:"391",table:"392",field:"393",tabs:"394",link:"395",previous:"395",hide:"397",text:"399",remove:"400"};
const labels={header:"머리글",footer:"바닥글"};

export function DocxHeaderDialog({source,close,save}:{
  source:HeaderSource;close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const generation=useRef(0);
  const [d,change]=useState(initial);
  const [error,fail]=useState("");
  const [loading,wait]=useState(false);
  useEffect(()=>{
    const el=dialog.current!;
    el.showModal();
    return ()=>{generation.current++;el.close();};
  },[]);
  const {kind,scope,action,index}=d;
  const whole=action==="hide"||action==="remove";
  const section=source.info[index];
  const status=useMemo(()=>{
    try {return source.describe(index,kind,scope);}
    catch (err) {return (err as Error).message;}
  },[source,index,kind,scope]);
  const current=typeof status==="string"?null:status;
  function update(patch:Partial<StoryDraft>) {change(prev=>({...prev,...patch}));fail("");}
  function reset(patch:Partial<StoryDraft>) {
    generation.current++;
    wait(false);
    const next={...initial,index,kind,action,scope,...patch};
    if (next.action==="previous") {
      try {next.inherit=source.describe(next.index,next.kind,next.scope).inherited;}
      catch (err) {fail((err as Error).message);return;}
    }
    change(next);
    fail("");
  }
  async function picture(file?:File) {
    const id=++generation.current;
    update({picture:undefined});
    wait(!!file);
    if (!file) return;
    try {
      if (file.size>imageBytes) throw Error("이미지는 8MB 이하로 선택하세요.");
      const bytes=new Uint8Array(await file.arrayBuffer());
      const format=bytes[0]===137?"png":"jpeg";
      if (!rasterPixels(bytes,format)) throw Error("이미지 형식과 크기를 확인하세요.");
      const bitmap=await createImageBitmap(file);
      const {width,height}=bitmap;
      bitmap.close();
      if (id===generation.current) update({picture:{bytes,format,width,height}});
    } catch(err) {
      if (id===generation.current) fail(err instanceof Error?err.message:"이미지를 읽을 수 없습니다.");
    } finally {if (id===generation.current) wait(false);}
  }
  let invalid="";
  try {validateStory(d,section.width);} catch(err) {invalid=(err as Error).message;}
  if (action==="link"&&(!safeLink(d.address)||!/^https?:\/\//i.test(d.address))) invalid="HTTP 또는 HTTPS 주소를 입력하세요.";
  if (action==="previous"&&current?.inherited===d.inherit) invalid="현재와 다른 연결 방식을 선택하세요.";
  if (typeof status==="string") invalid=status;
  const cell=(i:number,label:string)=><label key={i} className="block min-w-0">{label}
    <input aria-label={label} className={field} maxLength={300} value={d.cells[i]}
      onChange={e=>update({cells:d.cells.map((v,n)=>n===i?e.target.value:v)})}/>
  </label>;
  return <dialog ref={dialog} aria-label="머리글·바닥글 설정" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="m-auto w-[36rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/30">
    <form className="flex max-h-[94dvh] flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (invalid||loading) return;
      try {save(source.createCopy(d));} catch(err) {fail((err as Error).message);}
    }}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-5 py-4 text-blue-950">
        <Settings2 size={18}/><h2 className="flex-1 text-base font-semibold">머리글·바닥글 설정</h2>
        <button type="button" aria-label="설정 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto px-5 py-4">
        <div className="grid grid-cols-2 gap-3">
          <label>구역
            <select className={field} aria-label="구역" value={index} onChange={e=>{
              const n=Number(e.target.value);
              reset({index:n,scope:"default",action:action==="previous"&&!n?"link":action});
            }}>
              {source.info.map((_,i)=><option key={i} value={i}>{i+1}구역</option>)}
            </select>
          </label>
          <label>편집 영역
            <select className={field} aria-label="편집 영역" value={kind}
              onChange={e=>reset(e.target.value==="header"?{kind:"header",action:"image"}:{kind:"footer",action:"text"})}>
              {Object.entries(labels).map(([v,t])=><option key={v} value={v}>{t}</option>)}
            </select>
          </label>
          <label>작업
            <select className={field} aria-label="작업" value={action}
              onChange={e=>reset({action:e.target.value as StoryDraft["action"],scope:["hide","remove"].includes(e.target.value)?"default":scope})}>
              {(Object.keys(actions) as StoryDraft["action"][]).filter(k=>available(kind,k)).map(k=>
                <option key={k} value={k} disabled={k==="previous"&&!index}
                  data-command={"docx."+((k==="link"||k==="previous")&&kind==="footer"?"396":actionId[k])}>{actions[k]}</option>)}
            </select>
          </label>
          <label>적용할 쪽
            <select className={field} aria-label="적용할 쪽" value={scope} disabled={whole}
              onChange={e=>{
                const next=e.target.value as StoryDraft["scope"];
                if (action==="previous") reset({scope:next});
                else update({scope:next,link:-1});
              }}>
              <option value="default">{action==="hide"?"첫 쪽":action==="remove"?"구역 전체":source.split?"홀수 쪽":"기본"}</option>
              {!source.split&&<option value="odd" data-command="docx.398">홀수 쪽</option>}
              <option value="even" data-command="docx.399">짝수 쪽</option>
              {section.first&&<option value="first">첫 쪽</option>}
            </select>
          </label>
        </div>
        {current&&!whole&&<section className="space-y-2 rounded-lg border border-blue-100 bg-blue-50 p-3 text-blue-950">
          <div className="flex items-center justify-between gap-2">
            <strong>현재 {labels[kind]}</strong>
            <span className="text-xs">{current.inherited?"이전 구역과 연결":current.empty?"비어 있음":"독립 구역"}</span>
          </div>
          {current.text&&<p className="break-all rounded bg-white p-2">{current.text}</p>}
          <p className="text-xs">이미지 {current.images} · 표 {current.tables} · 필드 {current.fields} · 링크 {current.links.length}</p>
        </section>}
        {!source.split&&(scope==="odd"||scope==="even")&&
          <p className="text-xs text-amber-800">문서 전체에 홀짝 구분이 켜집니다. 기존 짝수 쪽 설정이 있으면 함께 표시됩니다.</p>}
        {action==="image"&&<>
          <label className="block">머리글 이미지
            <input key={index} className={field} type="file" accept="image/png,image/jpeg" aria-label="머리글 이미지"
              onChange={e=>void picture(e.target.files?.[0])}/>
          </label>
          <div className="grid grid-cols-2 gap-3">
            <label>너비 (pt)<input className={field} type="number" step="any" aria-label="너비" value={d.width}
              onChange={e=>update({width:e.target.value})}/></label>
            {cell(0,"대체 텍스트")}
          </div>
        </>}
        {action==="field"&&<label className="block">머리글 필드
          <select className={field} aria-label="머리글 필드" value={d.field} onChange={e=>update({field:e.target.value})}>
            {Object.entries(fields).map(([key,v])=><option key={key} value={key}>{v} ({key})</option>)}
          </select>
        </label>}
        {(action==="table"||action==="tabs")&&<div className="grid grid-cols-3 gap-2">
          {["왼쪽","가운데","오른쪽"].map((label,i)=>cell(i,label))}
        </div>}
        {action==="link"&&<>
          <label className="block">대상 링크
            <select className={field} aria-label="대상 링크" value={d.link} onChange={e=>update({link:Number(e.target.value)})}>
              <option value="-1">새 링크 추가</option>
              {current?.links.map((v,i)=><option key={i} value={i}>{i+1} · {v}</option>)}
            </select>
          </label>
          <label className="block">웹 주소<input className={field} aria-label="웹 주소" value={d.address}
            placeholder="https://" onChange={e=>update({address:e.target.value})}/></label>
        </>}
        {(action==="text"||action==="link"&&d.link<0)&&cell(0,"표시 문구")}
        {(["image","field","text"].includes(action)||action==="link"&&d.link<0)&&<label className="block">정렬
          <select className={field} aria-label="정렬" value={d.align} onChange={e=>update({align:e.target.value})}>
            <option value="left">왼쪽</option><option value="center">가운데</option><option value="right">오른쪽</option>
          </select>
        </label>}
        {action==="previous"&&<label className="flex items-center gap-2">
          <input type="checkbox" checked={d.inherit} onChange={e=>update({inherit:e.target.checked})}/>이전 구역 내용 사용
        </label>}
        <p className="text-xs leading-relaxed text-slate-600">{action==="hide"?"선택한 구역 첫 쪽의 머리글과 바닥글에서 현재 쪽 번호 필드만 숨깁니다.":
          action==="remove"?"선택한 구역의 기본·첫 쪽·짝수 쪽 머리글을 모두 비웁니다. 바닥글은 유지됩니다.":
          action==="previous"?"연결하면 현재 내용 대신 이전 구역의 내용이 표시됩니다. 연결을 끊으면 현재 내용을 복사합니다.":
          "선택한 구역의 내용을 독립적으로 편집합니다. 새 항목은 기존 내용 뒤에 추가됩니다."}</p>
      </div>
      {(invalid||error||loading)&&<p role="status" className="px-5 pb-2 text-amber-800">{loading?"이미지 확인 중":error||invalid}</p>}
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className="rounded border border-slate-300 px-3 py-2" onClick={close}>취소</button>
        <button type="submit" className="rounded bg-blue-700 px-3 py-2 font-semibold text-white disabled:opacity-50"
          disabled={!!invalid||loading}>머리글·바닥글 사본 저장</button>
      </footer>
    </form>
  </dialog>;
}
