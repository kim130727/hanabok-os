import {DocxDefaults,StyleGallery} from "./DocxDefaults";
import {emptyDefaults} from "../adapters/office/docxStyleDefaults";
import {useEffect,useRef,useState} from "react";
import {X} from "lucide-react";
import {inheritance,effectiveColor,changeStyle,defaultId,kinds,quickStyles,usedStyles,validateStyles,type StyleNode} from "../adapters/office/docxStyleGraph";
import type {readStyleModel} from "../adapters/office/docxStyleModel";

export function DocxStylePane({source,close,save}:{
  source:ReturnType<typeof readStyleModel>; close:()=>void; save:(bytes:Uint8Array)=>void;
}) {
  const pane=useRef<HTMLDialogElement>(null);
  const [model,set]=useState(source.model);
  const [view,open]=useState("스타일");
  const [draft,update]=useState(emptyDefaults);
  const [id,select]=useState(model.styles[0].id);
  const [filter,show]=useState("all");
  const [query,search]=useState("");
  const [table,chooseTable]=useState(0);
  const [error,fail]=useState("");
  useEffect(()=>{
    const el=pane.current!;
    el.showModal();
    return ()=>el.close();
  },[]);
  const {styles,tables,lists}=model;
  const used=usedStyles(model,source.usage);
  const quick=quickStyles(styles);
  const tableIds=new Set(styles.filter(s=>s.type==="table").map(s=>s.id));
  const missing=tables.filter(t=>t && !tableIds.has(t)).length+source.missing;
  const output=draft.fallback?{...model,tables:tables.map(t=>tableIds.has(t)?t:"")}:model;
  const invalid=validateStyles(output);
  const unchanged=model===source.model && !Object.values(draft).some(Boolean);
  const displayed=(filter:string,query:string)=>(filter==="quick"?quick:styles).filter(s=>
    (filter!=="used"||used.has(s.id)) && (filter!=="hidden"||s.hidden) &&
    (s.name+" "+s.id).toLowerCase().includes(query.trim().toLowerCase()));
  const rows=displayed(filter,query);
  function filterRows(mode:string,term:string) {
    show(mode);
    search(term);
    const matches=displayed(mode,term);
    if (matches.length && !matches.some(s=>s.id===id)) select(matches[0].id);
  }
  const item=styles.find(s=>s.id===id)!;
  const edit=(patch:Partial<StyleNode>)=>set({...model,styles:changeStyle(styles,id,patch)});
  const other=item.type==="character"?"paragraph":"character";
  const field="block mt-1 w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";
  const options=(kind:string)=>styles.filter(s=>s.type===kind).map((s,i)=>
    <option key={i} value={s.id}>{s.name} ({s.id})</option>);
  const path=inheritance(styles,id).reverse();
  const example=source.examples.get(id);
  const color=example && effectiveColor(styles,source.colors,example);
  const linked=lists.filter(n=>n.link===id||n.source===id||n.levels.includes(id));
  return <dialog ref={pane} aria-label="스타일 관리" onCancel={close} onKeyDown={e=>e.stopPropagation()}
    className="ml-auto mr-0 my-0 w-[26rem] max-w-full h-dvh max-h-dvh bg-white text-slate-800 shadow-xl backdrop:bg-slate-950/20">
    <form className="flex h-full flex-col text-sm" onSubmit={e=>{
      e.preventDefault();
      if (invalid || unchanged) return;
      try { save(source.createCopy(output,draft)); } catch(err) { fail(err instanceof Error?err.message:"사본을 저장하지 못했습니다."); }
    }} onChange={()=>fail("")}>
      <header className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
        <h2 className="text-base font-semibold text-blue-950">스타일 관리</h2>
        <button type="button" aria-label="스타일 관리 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div className="flex gap-1 border-b border-slate-200 px-3 pt-1" aria-label="스타일 관리 화면">
        {["스타일","문서 기본값","갤러리"].map(name=><button key={name} type="button" aria-pressed={view===name}
          className={"border-b-2 px-3 py-2 "+(view===name?"border-blue-800 font-semibold text-blue-900":"border-transparent text-slate-600")}
          onClick={()=>open(name)}>{name}</button>)}
      </div>
      <div key={view} className="min-h-0 flex-1 overflow-auto p-4 space-y-3">
        {view==="문서 기본값"?<DocxDefaults source={source} draft={draft} update={update} missing={missing}/>:
          view==="갤러리"?<StyleGallery source={source} model={model} set={set} select={key=>{
            select(key); search(""); show("all"); open("스타일");
          }}/>:<>
        <div className="flex gap-2">
          <input type="search" aria-label="스타일 검색" className={field} placeholder="이름 또는 ID" value={query} onChange={e=>filterRows(filter,e.target.value)}/>
          <select className={field} aria-label="스타일 필터" data-command="docx.320" value={filter} onChange={e=>filterRows(e.target.value,query)}>
            <option value="all">전체 ({styles.length})</option><option value="used">사용 중 ({used.size})</option>
            <option value="quick">빠른 스타일 ({quick.length})</option><option value="hidden">숨김</option>
          </select>
        </div>
        <select className="block w-full rounded border border-slate-200 p-1 text-sm" aria-label="문서 스타일" size={5}
          value={rows.some(s=>s.id===id)?id:""} onChange={e=>select(e.target.value)}>
          {!rows.length && <option disabled value="">일치하는 스타일 없음</option>}
          {rows.map((s,i)=><option className="px-2 py-1" key={i} value={s.id}>
            {kinds[s.type]} · {s.name}{s.isDefault?" (기본)":""}{s.hidden?" (숨김)":""}
          </option>)}
        </select>
        {rows.length>0 && <>
        <div className="rounded bg-slate-50 p-3 text-xs text-slate-700 break-words">
          <strong className="text-blue-950">{kinds[item.type]} · {item.id}</strong>
          <span> · {used.has(id)?"사용 중":"미사용"}</span>
          <p className="mt-1">상속 경로 · {path.join(" → ")}</p>
          {item.link && <p>연결 스타일 · {item.link}</p>}
          {linked.length>0 && <p>참조 목록 {linked.map(n=>n.id).join(", ")}</p>}
          <p className="mt-1">직접 문자 서식 {source.direct.get(id)??0}곳 · 지정값 유지</p>
          {color && <p>글자색 예시 · {color.value} ({color.origin})</p>}
        </div>
        <div className="grid grid-cols-2 gap-3">
          <label>스타일 이름<input className={field} data-command="docx.317" value={item.name} maxLength={253}
            onChange={e=>edit({name:e.target.value})}/></label>
          <label>기준 스타일<select aria-label="기준 스타일" className={field} data-command="docx.316" value={item.base} onChange={e=>edit({base:e.target.value})}>
            <option value="">없음</option>
            {item.base && !styles.some(s=>s.id===item.base) && <option value={item.base}>{item.base}</option>}
            {options(item.type)}
          </select></label>
          {(item.type==="character" || item.type==="paragraph") && <label>연결 스타일
            <select aria-label="연결 스타일" className={field} data-command="docx.311" value={item.link} onChange={e=>edit({link:e.target.value})}>
              <option value="">없음</option>{options(other)}
            </select>
          </label>}
          {(item.type==="paragraph" || item.type==="numbering") && <label>목록 연결
            <select aria-label="목록 연결" className={field} data-command="docx.313" value={item.num} onChange={e=>edit({num:e.target.value})}>
              <option value="">상속</option><option value="0">목록 해제</option>
              {lists.map(n=><option key={n.id} value={n.id}>목록 {n.id} · {n.source||n.link||"정의 "+n.abstract}</option>)}
            </select>
          </label>}
        </div>
        {(item.type==="character" || item.type==="table") &&
          <label className="flex items-center gap-2"><input type="checkbox" checked={item.isDefault}
            data-command={item.type==="character"?"docx.314":"docx.315"} onChange={e=>edit({isDefault:e.target.checked})}/>
            기본 {kinds[item.type]} 스타일
          </label>}
        <div className="flex flex-wrap items-center gap-3">
          <label className="flex items-center gap-1"><input type="checkbox" checked={item.hidden} data-command="docx.318"
            onChange={e=>edit({hidden:e.target.checked})}/>숨김</label>
          <label className="flex items-center gap-1"><input type="checkbox" checked={item.quick}
            onChange={e=>edit({quick:e.target.checked})}/>빠른 스타일</label>
          <label className="flex items-center gap-1"><input type="checkbox" checked={item.locked} data-command="docx.328"
            onChange={e=>edit({locked:e.target.checked})}/>스타일 잠금</label>
          <label className="flex items-center gap-1">순서<input className="w-16 rounded border border-slate-300 px-2 py-1"
            type="number" min="0" max="999999999" placeholder="99" data-command="docx.319" value={item.priority} onChange={e=>edit({priority:e.target.value})}/></label>
        </div>
        </>}
        {tables.length>0 && <fieldset className="grid min-w-0 grid-cols-2 gap-3 border-t border-slate-200 pt-2">
          <label>본문 표<select className={field} aria-label="본문 표" value={table} onChange={e=>chooseTable(+e.target.value)}>
            {tables.map((_,i)=><option key={i} value={i}>표 {i+1}</option>)}
          </select></label>
          <label>표 스타일<select className={field} data-command="docx.312" aria-label="표 스타일" value={tables[table]}
            onChange={e=>set({...model,tables:tables.map((t,i)=>i===table?e.target.value:t)})}>
            <option value="">기본 ({defaultId(styles,"table")||"없음"})</option>{options("table")}
          </select></label>
        </fieldset>}
        </>}
      </div>
      <footer className="border-t border-slate-200 p-4">
        {(invalid||error) && <p role="alert" className="mb-2 text-red-700 break-words">{invalid||error}</p>}
        <div className="flex justify-end gap-2">
          <button type="button" className="rounded border px-3 py-2" onClick={close}>취소</button>
          <button type="submit" disabled={!!invalid || unchanged}
            className="rounded bg-blue-800 px-3 py-2 text-white disabled:opacity-50">스타일 적용 사본 저장</button>
        </div>
      </footer>
    </form>
  </dialog>;
}
