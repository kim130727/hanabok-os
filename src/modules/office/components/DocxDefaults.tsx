import {useState} from "react";
import {ArrowDown,ArrowUp,X} from "lucide-react";
import {activateStyle,defaultUnits,metricKeys,moveGallery,type DefaultDraft} from "../adapters/office/docxStyleDefaults";
import {quickStyles,changeStyle,type StyleModel} from "../adapters/office/docxStyleGraph";
import type {readStyleModel} from "../adapters/office/docxStyleModel";

const field="block min-w-0 w-full mt-1 rounded border border-slate-300 bg-white px-2 py-1.5 text-sm";

export function DocxDefaults({source,draft,update,missing}:{
  source:ReturnType<typeof readStyleModel>;
  draft:DefaultDraft;
  update:(draft:DefaultDraft)=>void;
  missing:number;
}) {
  const current=source.defaults;
  return <div className="space-y-4">
    <p className="rounded bg-blue-50 p-3 text-xs text-blue-950">스타일이나 본문에 따로 지정한 값은 유지합니다. 빈칸은 현재 기본값을 바꾸지 않습니다.</p>
    <label className="block">기본 글꼴
      <input className={field} data-command="docx.323" value={draft.font} maxLength={65}
        placeholder={current.font||"지정 안 됨"} onChange={e=>update({...draft,font:e.target.value})}/>
    </label>
    <div className="grid grid-cols-2 gap-3">
      {metricKeys.map(key=>{
        const {label,min,max,factor}=defaultUnits[key];
        return <label key={key}>{label} ({key==="line"?"배":"pt"})
          <input className={field} type="number" aria-label={label} value={draft[key]}
            data-command={key==="size"?"docx.321":key==="line"?"docx.324":"docx.322"}
            min={min} max={max} step={key==="line"?0.025:1/factor}
            placeholder={current[key]||"지정 안 됨"} onChange={e=>update({...draft,[key]:e.target.value})}/>
        </label>;
      })}
    </div>
    <div className="rounded border border-slate-200 bg-slate-50 p-3">
      <div className="text-xs text-slate-600">글꼴·줄 높이 예시</div>
      <div className="mt-2 max-h-36 overflow-auto" style={{
        fontFamily:JSON.stringify(draft.font.trim()||current.font),
        fontSize:Math.min(32,Math.max(8,Number(draft.size||current.size)||11))+"pt",
        lineHeight:Math.max(0.5,Math.min(10,Number(draft.line||current.line)||1.2)),
      }}>문서 기본 스타일<br/>Office ABC 123</div>
    </div>
    <fieldset className="space-y-2 border-t border-slate-200 pt-3 text-sm">
      <label className="flex items-center gap-2">
        <input type="checkbox" data-command="docx.325" disabled={!missing} checked={draft.fallback}
          onChange={e=>update({...draft,fallback:e.target.checked})}/>
        없는 스타일 참조 {missing}곳에 기본값 적용
      </label>
      <label className="flex items-center gap-2">
        <input type="checkbox" data-command="docx.329" disabled={!source.canRestrict}
          checked={draft.restrict} onChange={e=>update({...draft,restrict:e.target.checked})}/>
        사본에 서식 제한 적용
      </label>
      <p className="text-xs text-slate-600">{source.canRestrict?
        "암호 없이 Word 서식 제한을 설정합니다. 이 사본은 하나복오피스에서 스타일 관리가 차단됩니다.":
        "문서 설정 부품이 없어 서식 제한을 추가할 수 없습니다."}</p>
    </fieldset>
  </div>;
}

export function StyleGallery({model,set,source,select}:{
  model:StyleModel;set:(model:StyleModel)=>void;source:ReturnType<typeof readStyleModel>;
  select:(id:string)=>void;
}) {
  const [pick,choose]=useState("");
  const [kind,type]=useState<"character"|"paragraph">("paragraph");
  const {styles}=model;
  const quick=quickStyles(styles);
  const names=new Set(styles.flatMap(s=>[s.name,s.id,s.latent??""]).map(v=>v.trim().toLowerCase()));
  const entries=source.defaults.entries.filter(e=>!names.has(e.name.trim().toLowerCase()));
  const selected=entries.find(e=>e.name===pick);
  return <div className="space-y-3">
    <div className="rounded bg-slate-50 p-3" data-command="docx.326">
      <label>잠재 스타일
        <select className={field} aria-label="잠재 스타일" value={pick} onChange={e=>choose(e.target.value)}>
          <option value="">{entries.length?"활성화할 이름 선택":"추가할 잠재 스타일 없음"}</option>
          {entries.map((e,i)=><option key={i} value={e.name}>{e.name}</option>)}
        </select>
      </label>
      <div className="mt-2 flex items-end gap-2">
        <select className={field} aria-label="활성화 종류" value={kind}
          onChange={e=>type(e.target.value==="paragraph"?"paragraph":"character")}>
          <option value="paragraph">문단</option><option value="character">문자</option>
        </select>
        <button className="shrink-0 rounded border border-slate-300 bg-white px-3 py-1.5 disabled:opacity-50" type="button"
          disabled={!selected} onClick={()=>{
            if (!selected) return;
            const style=activateStyle(styles,selected,kind);
            set({...model,styles:[...styles,style]});
            choose("");
            select(style.id);
          }}>활성화</button>
      </div>
    </div>
    <p className="text-xs text-slate-600">스타일 목록의 ‘빠른 스타일’에서 추가하세요. 순서를 바꾸면 표시된 항목에 1부터 우선순위를 부여합니다.</p>
    <ol data-command="docx.330" aria-label="스타일 갤러리" className="divide-y divide-slate-200">
      {quick.map((s,i)=><li key={s.id} className="flex items-center gap-1 py-1">
        <span className="w-7 text-center text-xs text-slate-500">{i+1}</span>
        <button type="button" className="min-w-0 flex-1 truncate text-left" onClick={()=>select(s.id)}>{s.name}</button>
        {[-1,1].map(step=><button type="button" className="rounded p-2 hover:bg-blue-50 disabled:opacity-30" key={step}
          data-command="docx.327" disabled={i+step<0||i+step>=quick.length} aria-label={s.name+(step<0?" 위로":" 아래로")}
          onClick={()=>set({...model,styles:moveGallery(styles,quick,i,step)})}>
          {step<0?<ArrowUp size={16}/>:<ArrowDown size={16}/>}
        </button>)}
        <button type="button" className="rounded p-2 hover:bg-blue-50" aria-label={s.name+" 갤러리에서 제거"}
          onClick={()=>set({...model,styles:changeStyle(styles,s.id,{quick:false})})}><X size={16}/></button>
      </li>)}
    </ol>
    {!quick.length && <p>표시할 빠른 스타일이 없습니다.</p>}
  </div>;
}
