import { useId } from "react";
import { ChevronLeft, ChevronRight, Search, SlidersHorizontal } from "lucide-react";
import { defaultQuery, type DocumentQuery, type searchDocuments } from "../adapters/office/documentSearch";

type Props = {
  query: DocumentQuery;
  result: ReturnType<typeof searchDocuments>;
  update: (patch: Partial<DocumentQuery>) => void;
};

const field = "min-w-0 rounded-md border border-slate-300 bg-white px-2 py-2 text-xs text-slate-800 focus-visible:outline-blue-700";
const button = field + " inline-flex items-center gap-1.5 font-semibold hover:bg-slate-50 disabled:opacity-40";
const formats = ["DOCX","XLSX","PPTX","HWP","HWPX","PDF","HTML","MD","TXT"];

export function DocumentSearch({query:q, result:r, update}: Props) {
  const errorId=useId();
  const count = [q.author,q.department,q.from,q.to,q.starred].filter(Boolean).length;
  return <div role="search" aria-label="문서 검색" className="space-y-2">
    <div className="flex flex-wrap items-center gap-2">
      <label className="relative min-w-[150px] flex-1">
        <Search aria-hidden="true" size={15} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-500"/>
        <input className={field+" w-full pl-8"} type="search" aria-label="문서 제목 검색" placeholder="문서 제목 검색"
          data-command-id="core.201" value={q.title} onChange={e=>update({title:e.target.value})}/>
      </label>
      <select aria-label="확장자" className={field} data-command-id="core.202" value={q.format}
        onChange={e=>update({format:e.target.value})}>
        <option value="">모든 형식</option>
        {formats.map(format=><option key={format}>{format}</option>)}
        <option value="HWP,HWPX">한글 (HWP/HWPX)</option>
        <option value="HTML,MD,TXT">HTML/MD/TXT</option>
      </select>
      <select aria-label="문서 정렬" className={field} value={q.order}
        onChange={e=>update({order:e.target.value as DocumentQuery["order"]})}>
        <option value="default">기본 순서</option>
        <optgroup label="수정일" data-command-id="core.208">
          <option value="date-desc">최근 수정순</option><option value="date-asc">오래된 수정순</option>
        </optgroup>
        <optgroup label="파일 크기" data-command-id="core.207">
          <option value="size-desc">큰 파일순</option><option value="size-asc">작은 파일순</option>
        </optgroup>
        <optgroup label="제목" data-command-id="core.209">
          <option value="title-asc">제목 오름차순</option><option value="title-desc">제목 내림차순</option>
        </optgroup>
      </select>
      <button type="button" className={button} onClick={()=>update({...defaultQuery,size:q.size})}>검색 초기화</button>
    </div>
    <details className="rounded-md border border-slate-200">
      <summary className="cursor-pointer px-3 py-2 text-xs font-semibold text-slate-700">
        <SlidersHorizontal aria-hidden="true" size={14} className="inline mr-1.5"/>상세 조건{count ? " ("+count+")" : ""}
      </summary>
      <div className="grid gap-3 px-3 pb-3 text-xs sm:grid-cols-2 lg:grid-cols-5">
        <label className="grid min-w-0 gap-1">작성자
          <select className={field} data-command-id="core.203" value={q.author} onChange={e=>update({author:e.target.value})}>
            <option value="">모든 작성자</option>
            {q.author && !r.authors.some(([id])=>String(id)===q.author) && <option value={q.author}>현재 목록에 없음</option>}
            {r.authors.map(([id,label])=><option key={id} value={id}>{label} (#{id})</option>)}
          </select>
        </label>
        <label className="grid min-w-0 gap-1">부서
          <select className={field} data-command-id="core.204" value={q.department} onChange={e=>update({department:e.target.value})}>
            <option value="">모든 부서</option><option value="none">부서 없음</option>
            {q.department && q.department!=="none" && !r.departments.some(([id])=>String(id)===q.department) &&
              <option value={q.department}>현재 목록에 없음</option>}
            {r.departments.map(([id,label])=><option key={id} value={id}>{label} (#{id})</option>)}
          </select>
        </label>
        <label className="grid min-w-0 gap-1">수정 시작일
          <input className={field} type="date" data-command-id="core.205" aria-invalid={r.invalidRange} aria-describedby={r.invalidRange?errorId:undefined}
            value={q.from} onChange={e=>update({from:e.target.value})}/>
        </label>
        <label className="grid min-w-0 gap-1">수정 종료일
          <input className={field} type="date" aria-invalid={r.invalidRange} aria-describedby={r.invalidRange?errorId:undefined}
            value={q.to} onChange={e=>update({to:e.target.value})}/>
        </label>
        <label className="inline-flex items-center gap-2 self-end py-2">
          <input type="checkbox" data-command-id="core.206" checked={q.starred}
            onChange={e=>update({starred:e.target.checked})}/>즐겨찾기만
        </label>
      </div>
    </details>
    {r.invalidRange && <p id={errorId} role="alert" className="text-xs text-rose-700">수정 종료일을 시작일과 같거나 늦게 지정하세요.</p>}
    <nav aria-label="검색 결과 페이지" data-command-id="core.210" className="flex flex-wrap gap-2 items-center text-xs">
      <span aria-live="polite" className="mr-auto text-slate-600">
        {r.total ? (r.start+1)+"–"+(r.start+r.rows.length)+" / " : ""}{r.total}건
      </span>
      <select className={field} aria-label="페이지당 문서 수" value={q.size} onChange={e=>update({size:Number(e.target.value)})}>
        {[5,10,25,50].map(n=><option key={n} value={n}>{n}개씩</option>)}
      </select>
      <button type="button" className={button} aria-label="이전 페이지" disabled={r.page<=1}
        onClick={()=>update({page:r.page-1})}><ChevronLeft size={15}/></button>
      <span>{r.page} / {r.pages}</span>
      <button type="button" className={button} aria-label="다음 페이지" disabled={r.page>=r.pages}
        onClick={()=>update({page:r.page+1})}><ChevronRight size={15}/></button>
    </nav>
  </div>;
}
