import { useModalFocus } from "./useOfficeFocus";
import { DocumentSearch } from "./DocumentSearch";
import { defaultQuery, localDay, searchDocuments, type DocumentQuery } from "../adapters/office/documentSearch";
import {useId, useCallback, useEffect, useMemo, useRef, useState, type ReactNode} from "react";
import {FolderOpen, Trash2, Star, Clock, History, FolderPlus} from "lucide-react";
import {changeFiles, editFolder, folderPath, initialLibrary, recentDocuments, removeFolder,
  type FileOperation, type LibraryState} from "../adapters/office/fileLibrary";
import {createWorkspaceMeta, DEFAULT_FOLDERS} from "../adapters/office/localWorkspaceMeta";
import type {OfficeDocumentItem} from "../types/office";

export function useFileLibrary(scope?: string) {
  const hostPackage = typeof __HANABOK_HOST_PACKAGE__ !== "undefined" && __HANABOK_HOST_PACKAGE__;
  const key = hostPackage || scope === undefined ? "" : "hanabok_library_v2:"+scope;
  const [warning,setWarning] = useState("");
  const [data,setData] = useState<LibraryState>(() => {
    if (hostPackage || !key) return initialLibrary([...DEFAULT_FOLDERS],{},{});
    try {
      const stored = localStorage.getItem(key);
      if (stored) {
        const parsed: LibraryState = JSON.parse(stored);
        parsed.folders.forEach(f=>folderPath(parsed.folders,f.id));
        return parsed;
      }
    } catch { /* Fall back to the previous account-scoped metadata. */ }
    const legacy = createWorkspaceMeta(scope);
    return initialLibrary(legacy.loadFolders(),legacy.loadDocFolderMap(),legacy.loadTrashMap());
  });
  const current = useRef(data);
  const commit = useCallback((update:(state:LibraryState)=>LibraryState) => {
    const next = update(current.current);
    current.current = next;
    setData(next);
    if (!hostPackage && key) {
      try { localStorage.setItem(key,JSON.stringify(next)); setWarning(""); }
      catch { setWarning("저장 공간을 확인하세요. 이번 변경은 현재 창에서만 유지됩니다."); }
    }
  },[hostPackage, key]);
  const opened = useCallback((id:number) => {
    commit(state=>({...state,recent:{...state.recent,[id]:new Date().toISOString()}}));
  },[commit]);
  const [view,setView] = useState<"all"|"recent"|"starred"|"trash">("all");
  const [folder,setFolder] = useState("");
  const [query,setQuery] = useState(defaultQuery);
  const updateQuery = useCallback((patch: Partial<DocumentQuery>) => {
    setQuery(current=>({...current,...patch,page:patch.page ?? 1}));
  }, []);
  return {data,commit,opened,warning,view,folder,query,updateQuery,
    setView(next:typeof view) { setView(next); updateQuery({}); },
    setFolder(id:string) { setFolder(id); updateQuery({}); },
  };
}

type Props = {
  library: ReturnType<typeof useFileLibrary>;
  documents: OfficeDocumentItem[];
  onOpen: (id:number)=>void;
  onTrash: (op:"trash"|"restore"|"purge", ids:number[])=>Promise<string>;
  actions?: (doc:OfficeDocumentItem)=>ReactNode;
  remoteTrash?: number[];
  readOnly?: boolean;
  local?: boolean;
};
const btn="inline-flex items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-50";
const primary="rounded-md bg-[#1b3c73] text-white px-3 py-2 text-xs font-semibold disabled:opacity-50";
const danger="rounded-md bg-rose-700 text-white px-3 py-2 text-xs font-semibold disabled:opacity-50";
const field="rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm min-w-0 max-w-full";
type DialogKind = FileOperation | "create" | "edit" | "remove" | "history";
const titles = {create:"새 폴더",edit:"폴더 이름 및 위치 변경",remove:"폴더 삭제",history:"파일함 변경 기록",
  move:"폴더 이동",trash:"휴지통으로 이동",restore:"복원",purge:"영구 삭제",forget:"최근 목록에서 제거",tag:"태그 편집"};

export function FileLibrary({library,documents,onOpen,onTrash,actions,remoteTrash,readOnly,local}:Props) {
  const {view,setView,folder,setFolder,data,commit}=library;
  const [checked,setChecked] = useState<number[]>([]);
  const [modal,setModal] = useState<{kind:DialogKind; docs:OfficeDocumentItem[]}|null>(null);
  const [text,setText]=useState("");
  const [destination,setDestination]=useState("");
  const [error,setError]=useState("");
  const [notice,setNotice]=useState("");
  const [busy,setBusy]=useState(false);
  const dialog = useRef<HTMLDialogElement>(null);
  const kind = modal?.kind;
  const trash = view==="trash";
  const paths = useMemo(()=>data.folders.map(f=>({...f,path:folderPath(data.folders,f.id)}))
    .sort((a,b)=>a.path.localeCompare(b.path,"ko")),[data.folders]);
  const selectedFolder = paths.find(f=>f.id===folder);
  const remote = new Set(remoteTrash);
  const trashed = documents.filter(d=>remote.has(d.id)||data.trash[d.id]);
  const active = documents.filter(d=>!remote.has(d.id)&&!data.trash[d.id]);
  const {query,updateQuery} = library;
  const result = useMemo(()=>{
    let source = trash ? trashed : active.filter(d=>!folder || data.assigned[d.id]===folder);
    if (view==="recent") source=recentDocuments(data,source);
    if (view==="starred") source=source.filter(d=>d.is_starred);
    return searchDocuments(source,query);
  },[documents,remoteTrash,folder,view,data,query]);
  const {rows} = result;
  useEffect(()=>{
    if (result.page !== query.page) updateQuery({page:result.page});
  },[result.page,query.page,updateQuery]);
  const selected = rows.filter(d=>checked.includes(d.id));
  const all = rows.length>0 && selected.length===rows.length;
  const rowKey = rows.map(d=>d.id).join(",");
  useEffect(()=>setChecked([]),[view,folder,rowKey,query]);
  useModalFocus(dialog,!!modal);
  const errorId=useId();
  useEffect(()=>{
    if(error) dialog.current?.querySelector<HTMLElement>('[aria-invalid="true"]')?.focus();
  },[error]);

  function show(kind:DialogKind, docs=selected) {
    setError(""); setNotice("");
    setDestination(kind==="edit" ? selectedFolder?.parent ?? "" : kind==="create" ? folder : "");
    setText(kind==="edit" ? selectedFolder?.name ?? "" : kind==="tag" ? (data.tags[docs[0].id]??[]).join(", ") : "");
    setModal({kind,docs});
  }
  async function submit() {
    if (!modal || busy) return;
    setBusy(true);
    const {kind,docs}=modal;
    const ids=docs.map(d=>d.id);
    try {
      let message="";
      if (kind==="create" || kind==="edit") {
        const next=editFolder(data,kind==="edit"?folder:"",text,destination);
        commit(()=>next);
        if (kind==="create") setFolder("f"+next.sequence);
      } else if (kind==="remove") {
        commit(s=>removeFolder(s,folder));
        setFolder(selectedFolder?.parent ?? "");
      } else if (kind==="trash" || kind==="restore" || kind==="purge") {
        message=await onTrash(kind,ids);
      } else if (kind!=="history") {
        commit(s=>changeFiles(s,kind,ids,kind==="move"?destination:text));
      }
      setNotice(message || (kind==="history" ? "" : titles[kind]+" 완료"));
      setChecked([]);
      setModal(null);
    } catch (e) { setError(e instanceof Error ? e.message : "처리할 수 없습니다."); }
    finally { setBusy(false); }
  }
  const options = paths.map(f=><option key={f.id} value={f.id}>{f.path}</option>);
  const tabs = [
    ["all","전체 문서",FolderOpen,active.length],
    ["recent","최근 문서",Clock,null],
    ["starred","즐겨찾기",Star,active.filter(d=>d.is_starred).length],
    ["trash","휴지통",Trash2,trashed.length],
  ] as const;
  return <section aria-label="파일함" className="min-w-0 space-y-3 text-sm text-slate-800">
    <div className="flex flex-wrap items-center justify-between gap-2">
      <div className="inline-flex flex-wrap rounded-lg bg-slate-100 p-1 gap-1">
        {tabs.map(([id,label,Icon,count])=> <button key={id} type="button"
          aria-pressed={view===id} onClick={()=>{setView(id);setFolder("");setNotice("");}}
          className={"inline-flex items-center gap-1.5 rounded-md px-2.5 py-2 font-semibold text-xs "+(view===id?"bg-white text-[#1b3c73] shadow-sm":"text-slate-600")}>
          <Icon size={14}/>{label}{count!==null && " ("+count+")"}
        </button>)}
      </div>
      <button className={btn} onClick={()=>show("history")}><History size={14}/>변경 기록</button>
    </div>
    {!trash && <div className="flex flex-wrap items-center gap-2">
      <select aria-label="폴더 보기" className={field+" w-56"} value={folder} onChange={e=>setFolder(e.target.value)}>
        <option value="">전체 폴더</option>{options}
      </select>
      {!readOnly && <>
        <button className={btn} data-command-id="core.192" onClick={()=>show("create")}><FolderPlus size={15}/>새 폴더</button>
        {folder && <>
          <button className={btn} data-command-id="core.191" onClick={()=>show("edit")}>이름·위치 변경</button>
          <button className={btn} data-command-id="core.194" onClick={()=>show("remove")}>폴더 삭제</button>
        </>}
      </>}
    </div>}
    <DocumentSearch query={query} result={result} update={patch=>{setNotice("");setChecked([]);updateQuery(patch);}}/>
    {library.warning && <p role="alert">{library.warning}</p>}
    <div role="status" aria-atomic="true" className="text-xs text-slate-700 empty:hidden">{notice}</div>
    {!readOnly && rows.length>0 && <div className="flex items-center flex-wrap gap-2 bg-slate-50 rounded-lg px-3 py-2">
      <label className="inline-flex items-center gap-2 text-xs font-semibold mr-auto">
        <input type="checkbox" aria-label="표시된 문서 전체 선택" checked={all}
          ref={el=>{if(el)el.indeterminate=!all && selected.length>0;}}
          onChange={()=>setChecked(all?[]:rows.map(d=>d.id))}/>
        {selected.length ? selected.length+"개 선택" : "전체 선택"}
      </label>
      {trash ? <>
        <button className={btn} data-command-id="core.197" disabled={!selected.length} onClick={()=>show("restore")}>선택 복원</button>
        <button className={btn} data-command-id="core.198" onClick={()=>show("purge",selected.length?selected:rows)}>
          {selected.length?"선택 영구 삭제":"현재 페이지 영구 삭제"}</button>
      </> : <>
        <button className={btn} data-command-id="core.195" disabled={!selected.length} onClick={()=>show("move")}>폴더 이동</button>
        <button className={btn} data-command-id="core.200" disabled={selected.length!==1} onClick={()=>show("tag")}>태그 편집</button>
        {view==="recent" && <button className={btn} data-command-id="core.199" disabled={!selected.length} onClick={()=>show("forget")}>최근 목록에서 제거</button>}
        <button className={btn} data-command-id="core.196" disabled={!selected.length} onClick={()=>show("trash")}>휴지통 이동</button>
      </>}
    </div>}
    <div className="divide-y divide-slate-200">
      {!rows.length && <p className="text-center py-8 text-slate-500">표시할 문서가 없습니다. 검색 조건이나 폴더를 확인하세요.</p>}
      {rows.map(d=><div key={d.id} className={"flex flex-wrap items-center gap-3 py-3 px-2 "+(checked.includes(d.id)?"bg-blue-50":"")}>
        {!readOnly && <input type="checkbox" aria-label={d.title+" 선택"} checked={checked.includes(d.id)}
          onChange={e=>setChecked(e.target.checked?[...checked,d.id]:checked.filter(id=>id!==d.id))}/>}
        <div className="flex-1 min-w-[140px] break-all">
          <button className="text-left font-semibold hover:text-blue-700" disabled={trash} onClick={()=>onOpen(d.id)}>{d.title}</button>
          <p className="mt-1 text-xs text-slate-500">{d.doc_type} · v{d.version} · {d.file_size<1024 ? d.file_size+" B" : Math.ceil(d.file_size/1024)+" KB"} · {d.created_by.display_name}{d.department ? " · "+d.department.name : ""} · {localDay(d.updated_at)}</p>
          {data.tags[d.id]?.map(tag=><span key={tag} className="inline-block mr-1 mt-1 px-2 py-0.5 bg-teal-50 rounded text-xs text-teal-800">#{tag}</span>)}
        </div>
        {!trash && <select aria-label={d.title+" 폴더 지정"} disabled={readOnly} className={field+" w-36"} value={data.assigned[d.id]??""}
          onChange={e=>commit(s=>changeFiles(s,"move",[d.id],e.target.value))}><option value="">미분류</option>{options}</select>}
        <div className="flex flex-wrap gap-1 items-center">
          {trash ? !readOnly && <>
            <button className={btn} onClick={()=>show("restore",[d])}>복원</button>
            <button className={btn} onClick={()=>show("purge",[d])}>영구 삭제</button>
          </> : <>
            {actions?.(d)}
            {!readOnly && <button className={btn} title="휴지통으로 이동" aria-label={d.title+" 휴지통으로 이동"} onClick={()=>show("trash",[d])}><Trash2 size={14}/></button>}
          </>}
        </div>
      </div>)}
    </div>
    {modal && kind && <dialog ref={dialog} aria-label={titles[kind]} onCancel={e=>busy?e.preventDefault():setModal(null)}
      className="m-auto p-5 w-[min(460px,94vw)] max-h-[90vh] bg-white text-slate-800 rounded-xl shadow-2xl backdrop:bg-slate-950/40">
      <form className="space-y-4" onSubmit={e=>{e.preventDefault();void submit();}}>
        <h2 className="text-lg font-bold">{titles[kind]}</h2>
        {kind==="history" ? <div className="max-h-[54vh] overflow-auto divide-y divide-slate-100">
          {!data.history.length && <p>변경 기록이 없습니다.</p>}
          {data.history.map((entry,i)=><div className="py-2 break-all" key={i}>
            <p className="font-semibold">{entry.action} {entry.detail}</p>
            <p className="text-xs text-slate-500">{new Date(entry.at).toLocaleString("ko-KR")} {entry.ids.map(id=>" #"+id).join("")}</p>
          </div>)}
        </div> : kind==="remove" ? <p className="break-all">‘{selectedFolder?.path}’ 폴더를 삭제할까요? 문서는 미분류로 이동합니다.</p>
          : kind==="create" || kind==="edit" ? null : <>
            <p className="break-all">{modal.docs[0].title}{modal.docs.length>1?" 외 "+(modal.docs.length-1)+"건":""}</p>
            {kind==="purge" && <p className="text-rose-700">{local?"현재 창의 사본을 삭제합니다. 디스크 원본은 유지됩니다.":"선택한 문서를 영구 삭제합니다. 되돌릴 수 없습니다."}</p>}
            {kind==="forget" && <p>원본은 전체 문서에 남습니다.</p>}
          </>}
        {(kind==="create"||kind==="edit"||kind==="tag") && <label className="block">{kind==="tag"?"태그 (쉼표로 구분)":"폴더 이름"}
          <input className={field+" block w-full mt-1"} aria-invalid={!!error} aria-describedby={error?errorId:undefined} value={text} onChange={e=>{setError("");setText(e.target.value);}} required={kind!=="tag"}/>
        </label>}
        {(kind==="create"||kind==="edit"||kind==="move") && <label className="block">{kind==="move"?"대상 폴더":"상위 폴더"}
          <select aria-invalid={kind==="move" && !!error} aria-describedby={kind==="move" && error?errorId:undefined} data-command-id="core.193" className={field+" block w-full mt-1"} value={destination} onChange={e=>setDestination(e.target.value)}>
            <option value="">{kind==="move"?"미분류":"최상위"}</option>{options}
          </select>
        </label>}
        {error && <p id={errorId} role="alert" className="text-rose-700">{error}</p>}
        <footer className="flex justify-end gap-2">
          {kind!=="history" && <button type="button" className={btn} disabled={busy} onClick={()=>setModal(null)}>취소</button>}
          <button type="submit" disabled={busy} className={kind==="purge"||kind==="remove"?danger:primary}>
            {kind==="history"?"닫기":kind==="purge"||kind==="remove"?"삭제 확인":"확인"}
          </button>
        </footer>
      </form>
    </dialog>}
  </section>;
}
