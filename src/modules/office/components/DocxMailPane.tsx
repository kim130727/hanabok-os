import {useEffect,useRef,useState} from "react";
import {ChevronLeft,ChevronRight,Mail,X} from "lucide-react";
import {zipSync} from "fflate";
import {groups,key,pictures,render,type List,type Recipient} from "../adapters/office/docxMailMerge";
import {readMailList} from "../adapters/office/docxMailData";
import type {MailSource} from "../adapters/office/docxMailXml";

const field="block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm";
const btn="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm disabled:opacity-40";
const number=(n:number)=>String(n).padStart(4,"0");
function fileName(rows:Recipient[]) {
  const ids=rows.map(r=>number(r.row));
  return "편지-"+(ids.length>12?ids[0]+"-외-"+(ids.length-1)+"명":ids.join("-"))+".docx";
}
function download(name:string,bytes:Uint8Array) {
  const link=document.createElement("a");
  link.href=URL.createObjectURL(new Blob([new Uint8Array(bytes)]));
  link.download=name;
  link.click();
  setTimeout(()=>URL.revokeObjectURL(link.href),30000);
}

export function DocxMailPane({source,prepare,close}:{
  source:MailSource;prepare:(bytes:Uint8Array)=>Promise<Uint8Array>;close:()=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [list,setList]=useState<List>();
  const [excluded,exclude]=useState(new Set<number>());
  const [page,move]=useState(0);
  const [blank,setBlank]=useState("");
  const [formats,setFormats]=useState(new Map<string,string>());
  const [busy,status]=useState("");
  const [error,fail]=useState("");
  useEffect(()=>{
    const pane=ref.current!;
    pane.showModal();
    pane.querySelector("input")?.focus();
    return ()=>pane.close();
  },[]);
  async function load(file:File) {
    setList(undefined);fail("");status("데이터를 읽고 있습니다.");
    move(0);exclude(new Set());setFormats(new Map());setBlank("");
    try {setList(await readMailList(file));}
    catch(e) {fail(e instanceof TypeError?"UTF-8 CSV 또는 XLSX 파일을 확인하세요.":(e as Error).message);}
    finally {status("");}
  }
  const batches=groups(list?.records??[],excluded,source.width);
  const index=Math.min(page,Math.max(0,batches.length-1)),batch=batches[index];
  const used=new Set(source.rules.flatMap(r=>r.kind==="value"?[key(r.name)]:[]));
  let nextIndex=0;
  const rowLabels=source.rules.map(r=>{
    if (r.kind==="next") nextIndex++;
    return batch?.[nextIndex]?batch[nextIndex].row+"행":"없음";
  });
  const columns=list?.headers.filter(h=>used.has(key(h)))??[];
  function preview(rows:Recipient[]) {
    const values=render(source.rules,list!.headers,rows,{blank,formats});
    if (values.reduce((n,v)=>n+v.length,0)>500000) throw Error("한 파일에 들어갈 데이터 양을 줄여 주세요.");
    return values;
  }
  let values:string[]=[],problem="";
  if (batch) {
    try {values=preview(batch);} catch(e) {problem=(e as Error).message;}
  }
  function toggle(row:number) {
    const next=new Set(excluded);
    if (next.has(row)) next.delete(row);else next.add(row);
    move(index);exclude(next);fail("");
  }
  async function save(all:boolean) {
    fail("");
    const items=all?batches:[batch],files:Record<string,Uint8Array>=Object.create(null);
    let size=0;
    try {
      if (all&&items.length>200) throw Error("한 번에 최대 200개 파일까지 묶을 수 있습니다.");
      for (const [i,rows] of items.entries()) {
        status((i+1)+" / "+items.length+" 파일 생성 중");
        if (all) await new Promise(resolve=>setTimeout(resolve,0));
        if (!ref.current?.open) return;
        const bytes=await prepare(source.save(preview(rows)));
        if (!ref.current?.open) return;
        if (!all) {download(fileName(rows),bytes);return;}
        size+=bytes.byteLength;
        if (size>32*1024*1024) throw Error("묶음이 32 MB를 넘습니다. 대상 행을 줄여 주세요.");
        files[fileName(rows)]=bytes;
      }
      download("편지-병합.zip",zipSync(files,{level:0}));
    } catch(e) {fail((e as Error).message);}
    finally {status("");}
  }
  return <dialog ref={ref} aria-label="편지 병합" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="my-auto ml-auto mr-2 w-[30rem] max-w-[96vw] max-h-[94dvh] rounded-xl bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex max-h-[94dvh] flex-col text-sm text-slate-800">
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 text-blue-950">
        <Mail size={18}/><h2 className="flex-1 text-base font-semibold">편지 병합</h2>
        <button aria-label="편지 병합 닫기" onClick={close}><X size={18}/></button>
      </header>
      <fieldset disabled={!!busy} className="min-h-0 min-w-0 space-y-3 overflow-y-auto p-4">
        {source.rules.length===0?<p>본문이나 표 셀에 <strong>{"{{이름}}"}</strong>처럼 열 이름을 입력하거나 Word 병합 필드가 있는 문서를 여세요.</p>:<>
          <label className="block font-medium" data-command="docx.611">받는 사람 목록
            <input className="mt-1 block w-full text-sm font-normal file:mr-2 file:cursor-pointer file:rounded-md file:border file:border-slate-300 file:bg-slate-50 file:px-3 file:py-1.5" type="file" accept=".csv,.xlsx" data-command="docx.612"
              onChange={e=>{const f=e.target.files?.[0];if(f) void load(f);}}/>
          </label>
          <p className="text-xs text-slate-600">UTF-8 CSV 또는 XLSX의 첫 번째 표시 시트 · 첫 행은 열 이름</p>
          {list&&<>
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-md bg-blue-50 p-2 text-blue-950" data-command="docx.618">
              <span>대상 {list.records.length-excluded.size}명 · 제외 {excluded.size}명</span>
              <div className="flex items-center gap-2">
                <button className={btn} aria-label="이전 결과" disabled={!index} onClick={()=>{move(index-1);fail("");}}><ChevronLeft size={16}/></button>
                <span>{batch?index+1:0} / {batches.length}</span>
                <button className={btn} aria-label="다음 결과" disabled={index+1>=batches.length} onClick={()=>{move(index+1);fail("");}}><ChevronRight size={16}/></button>
              </div>
            </div>
            <div data-command="docx.619" className="flex flex-wrap gap-3">
              {batch?.map(r=><button className="text-blue-700" key={r.row} onClick={()=>toggle(r.row)}>{r.row}행 제외</button>)}
              {!!excluded.size&&<select aria-label="제외한 행 복원" className="max-w-full rounded border border-slate-300" value=""
                onChange={e=>{if(e.target.value==="all"){exclude(new Set());fail("");}else toggle(Number(e.target.value));}}>
                <option value="" disabled>제외한 행 복원</option><option value="all">모두 복원</option>
                {[...excluded].map(n=><option value={n} key={n}>{n}행 복원</option>)}
              </select>}
            </div>
            <label className="flex flex-wrap items-center gap-2" data-command="docx.613">빈 값 표시
              <input className={field+" flex-1"} value={blank} placeholder="비워 두기" maxLength={100} onChange={e=>{setBlank(e.target.value);fail("");}}/>
            </label>
            {columns.map(h=><label key={h} className="grid grid-cols-2 items-center gap-2 break-words">
              {h} 형식
              <select aria-label={h+" 형식"} className={field} value={formats.get(h)??"auto"} onChange={e=>{
                const next=new Map(formats);
                if(e.target.value==="auto") next.delete(h);else next.set(h,e.target.value);
                setFormats(next);fail("");
              }}>
                <option value="auto">문서 지정 형식</option><option value="">원래 값</option>
                <optgroup label="숫자" data-command="docx.614">{pictures.slice(0,4).map(p=><option key={p}>{p}</option>)}</optgroup>
                <optgroup label="날짜" data-command="docx.615">{pictures.slice(4).map(p=><option key={p}>{p}</option>)}</optgroup>
              </select>
            </label>)}
            {!problem&&batch&&<section aria-label="병합 결과 미리보기" aria-live="polite" className="space-y-2 rounded-lg bg-slate-50 p-3">
              <h3 className="font-semibold">미리보기 · {batch[0].row}행</h3>
              {source.rules.map((r,i)=>r.kind==="next"?
                <p data-command="docx.617" key={i} className="border-t border-slate-200 pt-2 font-semibold">
                  다음 레코드 · {rowLabels[i]}</p>:
                <div key={i} data-command={r.kind==="if"?"docx.616":undefined} className="grid grid-cols-2 gap-2 break-words">
                  <span className="text-slate-600">{r.name}{r.kind==="if"?" · 조건":""}</span>
                  <span className="whitespace-pre-wrap">{values[i]||"—"}</span>
                </div>)}
            </section>}
          </>}
        </>}
      </fieldset>
      {(problem||error)&&<p className="break-words px-4 py-2 text-red-700" role="alert">{problem||error}</p>}
      {busy&&<p role="status" className="px-4 py-2">{busy}</p>}
      <footer data-command="docx.620" className="flex flex-wrap justify-end gap-2 border-t border-slate-200 p-3">
        <button className={btn} disabled={!!busy||!batch||!!problem} onClick={()=>void save(true)}>전체 ZIP 저장</button>
        <button className="rounded-md bg-blue-700 px-3 py-2 text-white disabled:opacity-40" disabled={!!busy||!batch||!!problem}
          onClick={()=>void save(false)}>현재 DOCX 저장</button>
      </footer>
    </div>
  </dialog>;
}
