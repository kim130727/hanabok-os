import {useEffect,useRef,useState} from "react";
import {FileText,X} from "lucide-react";
import {downloadName} from "../adapters/office/inputSafety.js";
import {content,encodings,htmlDocument,label,type Encoding,type Block} from "../adapters/office/docxConversion";
import {importDocument,type reviewDocument} from "../adapters/office/docxConversionXml";
import {downloadOfficeFile} from "./useOfficeFile";
import {useModalFocus} from "./useOfficeFocus";

type Review=ReturnType<typeof reviewDocument>;
export type Conversion={mode:"import"}|({mode:"review"|"export"}&Review);
const titles={import:"열기·가져오기",review:"접근성 검사",export:"HTML 내보내기"};
const button="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm hover:bg-slate-50 disabled:opacity-50";
const primary="rounded-md bg-blue-700 px-3 py-2 text-sm font-semibold text-white disabled:opacity-50";
const hint="text-xs leading-5 text-slate-600";
const field="mt-1 block min-w-0 w-full rounded-md border border-slate-300 bg-white p-2";
const fileTypes=[
  ["docx.691","DOCX·DOTX","템플릿을 열어 새 DOCX 사본으로 저장"],
  ["docx.692","DOCM","매크로 실행 없이 본문만 읽기"],
  ["docx.694","RTF","기본 텍스트와 줄바꿈만 변환"],
  ["docx.695","TXT","인코딩을 선택해 본문 가져오기"],
  ["docx.696","HTML","정제한 제목과 텍스트만 변환"],
];

function ReadingOrder({blocks,issues=[]}:{blocks:Block[];issues?:Review["issues"]}) {
  const [page,setPage]=useState(0);
  const [only,filter]=useState(false);
  const notes=new Map<number,string[]>();
  for (const {at,note} of issues) notes.set(at,[...notes.get(at)??[],note]);
  const items=blocks.map((block,at)=>({block,at})).filter(x=>!only||notes.has(x.at));
  const size=30;
  return <section data-command="docx.700" className="space-y-3">
    <div className="flex flex-wrap items-center justify-between gap-2">
      <h3 className="font-semibold">읽기 순서 · {blocks.length}개</h3>
      {!!issues.length&&<label className="flex items-center gap-1 text-xs">
        <input type="checkbox" checked={only} onChange={e=>{filter(e.target.checked);setPage(0);}}/>확인할 항목만</label>}
    </div>
    {!items.length&&<p className={hint}>표시할 본문이 없습니다.</p>}
    <ol className="divide-y divide-slate-200 rounded-lg border border-slate-200">
      {items.slice(page*size,(page+1)*size).map(({block,at})=><li key={at} value={at+1} className="space-y-1 p-3">
        <p className="text-xs font-semibold text-blue-800">{at+1} · {label(block)}</p>
        <p className="whitespace-pre-wrap break-all">{content(block)||"(비어 있음)"}</p>
        {notes.get(at)?.map(note=><p key={note} className="rounded bg-amber-50 px-2 py-1 text-xs leading-5 text-amber-900">{note}</p>)}
      </li>)}
    </ol>
    {items.length>size&&<div className="flex items-center justify-between">
      <button className={button} disabled={!page} onClick={()=>setPage(page-1)}>이전</button>
      <span>{page+1} / {Math.ceil(items.length/size)}</span>
      <button className={button} disabled={(page+1)*size>=items.length} onClick={()=>setPage(page+1)}>다음</button>
    </div>}
  </section>;
}

export function DocxConversionPane({source,title,close}:{source:Conversion;title:string;close:()=>void}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [file,setFile]=useState<File>();
  const [encoding,setEncoding]=useState<Encoding>("utf-8");
  const [result,setResult]=useState<Awaited<ReturnType<typeof importDocument>>>();
  const [error,fail]=useState("");
  const [busy,working]=useState(false);
  useEffect(()=>{
    if (!file) return;
    let active=true;
    working(true);
    importDocument(file,encoding).then(data=>{if (active) setResult(data);},e=>{
      if (active) fail(e instanceof Error?e.message:"문서 형식을 확인하세요.");
    }).finally(()=>{if (active) working(false);});
    return ()=>{active=false;};
  },[file,encoding]);
  function exportHtml(review:Review) {
    const html=htmlDocument(review.blocks,title);
    const link=document.createElement("a");
    const url=URL.createObjectURL(new Blob([html],{type:"text/html;charset=utf-8"}));
    link.download=downloadName(title,"docx").slice(0,-5)+".html";
    link.href=url;link.click();
    setTimeout(()=>URL.revokeObjectURL(url),30000);
  }
  const name=titles[source.mode];
  const tables=source.mode==="review"?source.issues.filter(i=>source.blocks[i.at].kind==="table").length:0;
  return <dialog ref={dialog} aria-label={name} onCancel={e=>{e.preventDefault();close();}}
    onKeyDown={e=>e.stopPropagation()} className="my-0 mr-0 ml-auto h-[100dvh] max-h-[100dvh] w-[29rem] max-w-full bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex h-full flex-col">
      <header className="flex items-center gap-2 border-b border-slate-200 p-4 text-blue-950">
        <FileText size={20}/><h2 className="flex-1 text-base font-semibold">{name}</h2>
        <button aria-label="창 닫기" data-initial-focus={source.mode!=="import"||undefined} onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 flex-1 space-y-4 overflow-y-auto p-4">
        {source.mode==="import"?<>
          <label className="block font-semibold">가져올 파일
            <input type="file" data-initial-focus className={field+" font-normal"} accept=".docx,.dotx,.docm,.txt,.html,.htm,.rtf"
              onChange={e=>{setResult(undefined);fail("");setEncoding("utf-8");setFile(e.target.files?.[0]);}}/>
          </label>
          {file&&/\.txt$/i.test(file.name)&&<label className="block">TXT 인코딩
            <select aria-label="TXT 인코딩" className={field} value={encoding} onChange={e=>{
              setResult(undefined);fail("");setEncoding(e.target.value as Encoding);
            }}>{encodings.map(id=><option key={id} value={id}>{id.toUpperCase()}</option>)}</select>
          </label>}
          {!file&&<div className="space-y-3 rounded-lg bg-slate-50 p-3">
            {fileTypes.map(([id,type,description])=><div key={id} data-command={id}>
              <strong className="text-blue-900">{type}</strong><p className={hint}>{description}</p>
            </div>)}
          </div>}
          <p className={hint}>Word 파일은 16MB, 텍스트 형식은 1MB까지 지원합니다. 현재 문서는 그대로 유지됩니다.</p>
          {busy&&<p role="status">파일을 읽고 있습니다…</p>}
          {error&&<p role="alert" className="break-all text-red-700">{error}</p>}
          {result&&<>
            <p role="status" className="rounded-lg bg-blue-50 p-3 leading-6 text-blue-950">{result.notice}</p>
            <ReadingOrder blocks={result.blocks}/>
          </>}
        </>:<>
          {source.mode==="review"?<section className="space-y-2">
            <h3 className="font-semibold">확인할 문제 · {source.issues.length}건</h3>
            <div className="grid grid-cols-2 gap-2">
              <div data-command="docx.698" className="rounded-lg bg-blue-50 p-3 text-blue-950">제목 수준 <strong>{source.issues.length-tables}건</strong></div>
              <div data-command="docx.699" className="rounded-lg bg-blue-50 p-3 text-blue-950">표 머리글 <strong>{tables}건</strong></div>
            </div>
            <p className={hint}>본문 문단과 표의 저장 순서입니다. 병합 셀과 떠 있는 개체의 실제 읽기 순서는 별도로 확인하세요.</p>
          </section>:<p className="rounded-lg bg-blue-50 p-3 leading-6 text-blue-950">
            제목, 문단, 표와 표시된 머리글을 HTML로 저장합니다. 그림, 링크 동작, 쪽 배치, 병합과 글자 서식은 제외합니다.
          </p>}
          <ReadingOrder blocks={source.blocks} issues={source.mode==="review"?source.issues:[]}/>
        </>}
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-4">
        <button className={button} onClick={close}>닫기</button>
        {source.mode==="export"&&<button className={primary} disabled={!source.blocks.length} onClick={()=>exportHtml(source)}>HTML 저장</button>}
        {source.mode==="import"&&result?.copy&&file&&<button className={primary}
          onClick={()=>downloadOfficeFile(result.copy!,file.name.replace(/\.[^.]+$/,"")+" (사본)","docx")}>DOCX 사본 저장</button>}
      </footer>
    </div>
  </dialog>;
}
