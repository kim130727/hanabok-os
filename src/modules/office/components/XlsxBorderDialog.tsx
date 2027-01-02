import {useRef,useState} from "react";
import {Grid2X2} from "lucide-react";
import type {CellStyleDraft} from "./XlsxCellStyleDialog";
import {shade,type BorderBrush,type BorderSide,type StylePatch} from "../adapters/office/xlsxCellStyle.js";
import {useModalFocus} from "./useOfficeFocus";

const styles=[["double","이중"],["thick","굵게"],["thin","가늘게"],["dotted","점선"]] as const;
const positions=[
  ["left","왼쪽",10,10,10,96],["right","오른쪽",166,10,166,96],
  ["top","위쪽",10,10,166,10],["bottom","아래쪽",10,96,166,96],
  ["diagonalDown","↘ 하향",10,10,166,96],["diagonalUp","↗ 상향",10,96,166,10]
] as const;
const names=["배경 1","텍스트 1","배경 2","텍스트 2","강조 1","강조 2","강조 3","강조 4","강조 5","강조 6"];
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const option="inline-flex flex-1 items-center justify-center gap-1 rounded-md border border-slate-300 px-2 py-2 text-xs font-semibold hover:bg-slate-50 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900";
export function XlsxBorderDialog({draft,busy,close,apply}:{
  draft:CellStyleDraft;busy:boolean;close:()=>void;apply:(patch:StylePatch)=>Promise<void>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [patch,update]=useState<StylePatch>({});
  const [error,fail]=useState("");
  const [working,setWorking]=useState(false);
  const {info}=draft;
  const {theme}=info;
  const [brush,setBrush]=useState<BorderBrush>({style:"thin"});
  const [erase,setErase]=useState(false);
  const [angle,setAngle]=useState(String(info.rotation===255?0:info.rotation));
  const stacked=(patch.rotation??info.rotation)===255;
  const changed=!!patch.edges || patch.rotation!==undefined || patch.vertical!==undefined;
  const edges={...info.edges,...patch.edges};
  const diagonal=patch.edges?.diagonalUp||patch.edges?.diagonalDown;
  if (diagonal) {
    if (edges.diagonalUp) edges.diagonalUp=diagonal;
    if (edges.diagonalDown) edges.diagonalDown=diagonal;
  }
  // Excel stores both directions with the same color and line style.
  function paint(keys:BorderSide[],clear=erase) {
    const next={...patch.edges};
    for (const key of keys) {
      next[key]=clear?null:brush;
      if (!clear && (key==="diagonalUp"||key==="diagonalDown")) {
        const other=key==="diagonalUp"?"diagonalDown":"diagonalUp";
        // Never copy a direction from the preview cell to the whole range.
        if (next[other]) next[other]=brush;
      }
    }
    change({edges:next});
  }
  function reset() {
    setAngle(String(info.rotation===255?0:info.rotation));
    setBrush({style:"thin"});
    setErase(false);
    update({});
    fail("");
  }
  useModalFocus(dialog);
  function change(values:StylePatch) {
    update(old=>({...old,...values}));
    fail("");
  }
  async function submit() {
    if (!changed || busy || working) return;
    setWorking(true);
    try {await apply(patch);close();}
    catch (e) {fail(e instanceof Error?e.message:"스타일을 적용할 수 없습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="테두리 상세" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <Grid2X2 size={18} className="text-emerald-700"/>테두리 상세
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name} · {draft.range}</span>
      </header>
      <fieldset disabled={working} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <div className="flex items-center justify-between gap-2 text-xs">
          <strong>선 종류</strong><span className="text-slate-600">선과 색을 고른 뒤 위치를 누르세요.</span>
        </div>
        <div className="flex gap-1">
          {styles.map(([style,label],i)=><button key={style} type="button" data-command={"xlsx."+(951+i)}
            className={option+" flex-col"} aria-pressed={!erase&&brush.style===style}
            onClick={()=>{setErase(false);setBrush({...brush,style});}}>
            <span aria-hidden className="w-8 border-current" style={{borderTopStyle:style==="double"?"double":style==="dotted"?"dotted":"solid",borderTopWidth:style==="thin"?1:style==="dotted"?2:3}}/>{label}
          </button>)}
          <button className={option} type="button" aria-pressed={erase} onClick={()=>setErase(!erase)}>지우개</button>
        </div>
        <div className="flex items-center gap-2 text-xs">
          <button type="button" className={option+" flex-none"} aria-pressed={!erase&&!brush.rgb&&brush.theme===undefined}
            onClick={()=>{setErase(false);setBrush({style:brush.style});}}>자동</button>
          <label className="flex items-center gap-1 font-semibold">RGB
            <input type="color" data-command="xlsx.957" aria-label="RGB 선 색" className="h-8 w-9 cursor-pointer"
              value={brush.rgb??"#000000"} onChange={e=>{setErase(false);setBrush({style:brush.style,rgb:e.target.value});}}/>
          </label>
          <select className={field+" mt-0 flex-1"} aria-label="테마 선 색" data-command="xlsx.958" value={brush.theme??""}
            onChange={e=>{setErase(false);setBrush({style:brush.style,theme:e.target.value===""?undefined:Number(e.target.value)});}}>
            <option value="">테마 선 색</option>
            {names.map((label,i)=><option key={i} value={i} disabled={!theme.colors[i]}>{label} {theme.colors[i]}</option>)}
          </select>
          <span aria-hidden className="h-5 w-5 shrink-0 rounded border border-slate-300" style={{background:brush.rgb??theme.colors[brush.theme??-1]??"#111827"}}/>
        </div>
        <section className="grid grid-cols-2 items-center gap-2 rounded-lg bg-slate-50 p-2" aria-label="셀별 테두리">
          <div>
            <svg viewBox="0 0 176 106" className="w-full" role="img" aria-label="첫 셀 미리보기">
              <rect x="10" y="10" width="156" height="86" fill="white" stroke="#cbd5e1" strokeDasharray="3 3"/>
              {positions.map(([key,,x1,y1,x2,y2])=>{
                const edge=edges[key];
                if (!edge) return null;
                const color=edge.theme===undefined?edge.rgb??"#111827":shade(theme.colors[edge.theme],"tint" in edge?edge.tint??0:0);
                const coord={x1,y1,x2,y2};
                return <g key={key}>
                  <line {...coord} stroke={color} strokeWidth={edge.style==="thin"?1:edge.style==="dotted"?2:4}
                    strokeDasharray={edge.style==="dotted"?"2 3":undefined}/>
                  {edge.style==="double" && <line {...coord} stroke="white" strokeWidth="1.6"/>}
                </g>;
              })}
              <text x="88" y={stacked?53:((patch.vertical??info.vertical)==="top"?27:(patch.vertical??info.vertical)==="bottom"?80:53)}
                textAnchor="middle" dominantBaseline="central" fontSize="15" fontWeight="600" fill="#334155"
                style={{writingMode:stacked?"vertical-rl":"horizontal-tb"}} transform={stacked?undefined:"rotate("+(-Number(angle))+" 88 53)"}>가나다</text>
            </svg>
            <p className="text-center text-xs text-slate-600">{info.address} 미리보기</p>
          </div>
          <div className="grid grid-cols-2 gap-1">
            {positions.map(([key,label],i)=><button key={key} type="button" className={option+" whitespace-nowrap px-1"}
              aria-pressed={!!edges[key]} data-command={i>=4?"xlsx."+(951+i):undefined} onClick={()=>paint([key])}>{label}</button>)}
            <button type="button" className={option} onClick={()=>paint(["left","right","top","bottom"],false)}>네 면</button>
            <button type="button" className={option} onClick={()=>paint(positions.map(([key])=>key),true)}>선 없음</button>
          </div>
        </section>
        <p className="text-xs text-slate-600">선택한 각 셀에 적용합니다. 두 대각선의 선 종류와 색은 같습니다.</p>
        <div className="grid grid-cols-3 items-end gap-2 text-xs font-semibold">
          <label>회전 각도 (°)
            <input type="number" className={field} data-command="xlsx.959" min={-90} max={90} step={1} required
              value={angle} disabled={stacked} onChange={e=>{setAngle(e.target.value);change({rotation:e.target.valueAsNumber});}}/>
          </label>
          <label className="flex h-10 items-center justify-center gap-1">
            <input type="checkbox" data-command="xlsx.960" className="accent-emerald-700" checked={stacked}
              onChange={e=>change({rotation:e.target.checked?255:Number(angle)})}/>세로 쓰기
          </label>
          <label>세로 정렬
            <select className={field} value={patch.vertical??""} onChange={e=>change({vertical:(e.target.value||undefined) as StylePatch["vertical"]})}>
              <option value="">유지 · {info.vertical==="top"?"위":info.vertical==="center"?"가운데":info.vertical==="bottom"?"아래":"기존"}</option>
              <option value="top">위쪽</option><option value="center">가운데</option><option value="bottom">아래쪽</option>
            </select>
          </label>
        </div>
        <p className="text-xs leading-5 text-slate-600">적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다. 일부 효과는 Excel에서 확인하세요.</p>
        {error&&<p role="alert" className="text-sm text-red-700">{error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="mr-auto text-xs text-slate-600" disabled={working} onClick={reset}>선택 초기화</button>
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!changed||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
