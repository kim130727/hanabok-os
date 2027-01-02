import {previewFormatString} from "../adapters/office/xlsxFormatString.js";
import {useId,useRef,useState} from "react";
import {Hash,ArrowRight} from "lucide-react";
import type {CellStyleDraft} from "./XlsxCellStyleDialog";
import type {StylePatch} from "../adapters/office/xlsxCellStyle.js";
import {numberCode,type NumberRule} from "../adapters/office/xlsxNumberFormat.js";
import {useModalFocus} from "./useOfficeFocus";

const rules=[
  ["parentheses","음수 괄호"],["red","음수 빨간색"],["hideZero","0 숨김"],["prefix","텍스트 접두사"],
  ["optional","소수 선택 자리"],["significant","유효 숫자"],["fraction","분모 고정"],
  ["condition","조건부 숫자"],["date","로캘 날짜"],["elapsed","경과 시간"]
] as const;
const inputs={
  optional:["최대 소수 자릿수","places",1,12],
  significant:["유효 숫자 자릿수","digits",1,15],
  fraction:["고정 분모","denominator",2,999],
  condition:["기준값 이상은 파랑, 미만은 빨강","threshold",1,999999999]
} as const;
const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white p-2 text-sm font-normal focus-visible:outline-2 focus-visible:outline-emerald-700";
const defaults={places:3,digits:3,denominator:8,threshold:100,prefix:"품목 ",locale:"ko-KR"} as const;

function sample({kind,...params}:NumberRule) {
  const {prefix,places,digits,denominator,threshold,locale}={...defaults,...params};
  switch (kind) {
    case "parentheses":return ["-1234.5","(1,234.50)"];
    case "red":return ["-1234.5","-1,234.50","text-red-700"];
    case "hideZero":return ["0","빈칸"];
    case "prefix":return ["ABC",prefix+"ABC"];
    case "optional":return ["12.3401",Number((12.3401).toFixed(places)).toString()];
    case "significant":return ["12345",(12345).toExponential(digits-1).replace("e+4","E+04")];
    case "fraction":return ["1.5","1 "+Math.round(denominator/2)+"/"+denominator];
    case "condition":return ["125","125.00",125>=threshold?"text-blue-700":"text-red-700"];
    case "date":return ["45292",{"ko-KR":"2024년 1월 1일 월요일","en-US":"January 1, 2024","ja-JP":"2024年1月1日 月曜日"}[locale]];
    case "custom":return [];
    case "elapsed":return ["1.5","36:00:00"];
  }
}

const examples=[
  ["백슬래시 문자","0\\%",42],
  ["인용 문자열",'0" kg"',12],
  ["별표 채우기","0*-",7],
  ["공백 예약","0_)",42],
  ["0 채움","000000",42],
  ["# 선택 자리","0.###",12.34],
  ["? 자리 정렬","0.???",12.3],
  ["천 단위 축소",'0," K"',18000],
  ["퍼센트 두 개",'0.00%"%"',0.0123]
] as const;

function FormatEditor({code,valid,change,back}:{
  code:string;valid:boolean;change:(code:string)=>void;back:()=>void;
}) {
  const sample=examples.find(([,pattern])=>pattern===code)?.[2]??1234.5;
  const id=useId();
  const input=useRef<HTMLInputElement>(null);
  return <>
    <div className="flex items-center justify-between gap-2 text-xs">
      <label htmlFor={id} className="font-semibold">서식 문자열</label>
      <button type="button" className="rounded px-2 py-1 text-emerald-800 underline" onClick={back}>기본 형식으로</button>
    </div>
    <input autoFocus id={id} ref={input} value={code} spellCheck={false} autoComplete="off"
      aria-invalid={!valid&&!!code} aria-describedby={id+"-hint"} data-command="xlsx.990"
      placeholder={'#,##0.00" 원"'} className={field+" font-mono"} onChange={e=>change(e.target.value)}/>
    <div className="grid grid-cols-3 gap-1.5" role="group" aria-label="서식 예제">
      {examples.map(([label,pattern],i)=><button key={label} type="button" aria-label={label} aria-pressed={code===pattern}
        className="min-w-0 rounded-md border border-slate-300 px-1 py-1.5 text-xs hover:bg-slate-50 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900"
        data-command={"xlsx."+(981+i)} title={pattern}
        onClick={()=>{change(pattern);input.current?.focus();}}>
        <span className="block font-semibold">{label}</span>
        <code className="mt-1 block truncate text-slate-600">{pattern}</code>
      </button>)}
    </div>
    <div className="rounded-lg bg-slate-50 px-3 py-2 text-xs">
      <div className="mb-1 flex justify-between font-semibold text-slate-600"><span>예시 값</span><span>표시 결과</span></div>
      {valid?[sample,-sample,0,"ABC"].map(value=>{
        const text=previewFormatString(code,value);
        return <div key={value} className="flex justify-between gap-2 py-0.5 font-mono">
          <span>{value}</span><span className="min-w-0 whitespace-pre-wrap break-all text-emerald-900">{text||"빈칸"}</span>
        </div>;
      }):<p className="py-2 text-slate-600">코드를 입력하거나 예제를 선택하세요.</p>}
    </div>
    <p id={id+"-hint"} className="text-xs leading-5 text-slate-600">양수, 음수, 0, 텍스트 순으로 최대 네 구역을 세미콜론으로 나눕니다. 글자는 큰따옴표로 감싸세요. 공백과 채우기 폭은 예시입니다.</p>
  </>;
}

export function XlsxNumberFormatDialog({draft,busy,close,apply}:{
  draft:CellStyleDraft;busy:boolean;close:()=>void;apply:(patch:StylePatch)=>Promise<void>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const [kind,pick]=useState<NumberRule["kind"]>();
  const [fields,setFields]=useState<Required<Omit<NumberRule,"kind"|"code">>>({...defaults});
  const [custom,setCustom]=useState(draft.info.formatCode??"");
  const [working,setWorking]=useState(false);
  const [error,fail]=useState("");
  useModalFocus(dialog);
  const {info}=draft;
  const current=info.formatCode??(info.numFmtId?"기본 형식 "+info.numFmtId:"일반");
  const editing=kind==="custom";
  const rule=kind?{kind,...fields,code:custom}:null;
  const input=kind&&kind in inputs?inputs[kind as keyof typeof inputs]:null;
  let code="",validation="";
  if (rule && (!editing||custom)) {
    try {code=numberCode(rule);}
    catch(e) {validation=e instanceof Error?e.message:"옵션을 확인하세요.";}
  }
  const [before,after,tone]=rule&&code?sample(rule):[];
  const changed=!!code;
  function reset() {pick(undefined);setCustom(info.formatCode??'');setFields({...defaults});fail("");}
  async function submit() {
    if (!changed||!rule||busy||working) return;
    setWorking(true);
    try {await apply({numberFormat:rule});close();}
    catch(e) {fail(e instanceof Error?e.message:"숫자 형식을 적용할 수 없습니다.");setWorking(false);}
  }
  return <dialog ref={dialog} aria-label="숫자 형식 세부" onCancel={e=>{e.preventDefault();if (!working) close();}}
    onKeyDown={e=>{e.stopPropagation();if ((e.ctrlKey||e.metaKey)&&e.key==="s") e.preventDefault();}}
    className="m-auto w-[min(492px,94vw)] rounded-xl bg-white p-0 text-slate-800 shadow-xl backdrop:bg-slate-950/40">
    <form className="flex max-h-[92vh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 px-4 py-3 font-bold">
        <Hash size={18} className="text-emerald-700"/>숫자 형식 세부
        <span className="ml-auto max-w-[60%] truncate rounded bg-emerald-50 px-2 py-1 text-xs text-emerald-900">{draft.name} · {draft.range}</span>
      </header>
      <fieldset disabled={working} className="min-h-0 min-w-0 space-y-3 overflow-auto px-4 py-3 text-sm">
        <div className="flex items-center gap-2 text-xs text-slate-600">
          <span className="shrink-0 font-semibold">{info.address} 현재 형식</span>
          <code className="min-w-0 truncate" title={current}>{current}</code>
        </div>
        {editing?<FormatEditor code={custom} valid={!!code} change={value=>{setCustom(value);fail("");}} back={()=>{pick(undefined);fail("");}}/>:<>
        <div className="grid grid-cols-2 gap-1.5" role="group" aria-label="표시 형식 선택">
          {rules.map(([value,label],i)=><button key={value} type="button" data-command={"xlsx."+(971+i)}
            aria-pressed={kind===value} onClick={()=>{pick(value);fail("");}}
            className="rounded-md border border-slate-300 px-2 py-2 text-xs font-semibold hover:bg-slate-50 focus-visible:outline-emerald-700 aria-pressed:border-emerald-700 aria-pressed:bg-emerald-50 aria-pressed:text-emerald-900">{label}</button>)}
        </div>
        <button type="button" className="w-full rounded-md border border-emerald-700 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-50"
          onClick={()=>{pick("custom");fail("");}}>서식 문자열 편집</button>
        {kind==="prefix" && <label className="block text-xs font-semibold">텍스트 앞에 표시할 내용
          <input className={field} value={fields.prefix} maxLength={32} onChange={e=>{setFields({...fields,prefix:e.target.value});fail("");}}/>
        </label>}
        {input && <label className="block text-xs font-semibold">{input[0]} ({input[2]}~{input[3]})
          <input type="number" min={input[2]} max={input[3]} step={1} className={field} required
            value={Number.isNaN(fields[input[1]])?"":fields[input[1]]} onChange={e=>{setFields({...fields,[input[1]]:e.target.valueAsNumber});fail("");}}/>
        </label>}
        {kind==="date" && <label className="block text-xs font-semibold">날짜 언어
          <select className={field} value={fields.locale} onChange={e=>{setFields({...fields,locale:e.target.value as typeof fields.locale});fail("");}}>
            <option value="ko-KR">한국어 (대한민국)</option><option value="en-US">영어 (미국)</option><option value="ja-JP">일본어 (일본)</option>
          </select>
        </label>}
        <section aria-label="표시 예시" className="space-y-2 rounded-lg bg-slate-50 p-3 text-xs text-slate-600">
          {code?<><div className="flex items-center gap-2"><span>예시</span><span>{before}</span><ArrowRight size={14}/>
            <strong className={"min-w-0 break-all whitespace-pre-wrap text-sm "+(tone??"text-emerald-900")}>{after}</strong></div>
            <code className="block break-all">{code}</code></>:<p>형식을 고르면 예시와 저장할 코드가 표시됩니다.</p>}
        </section>
        </>}
        <p className="text-xs leading-5 text-slate-600">값과 수식은 유지됩니다. 적용하면 편집기가 다시 열리고 실행 취소 기록이 초기화됩니다. 색상과 날짜 등은 Excel에서 확인하세요.</p>
        {(validation||error)&&<p role="alert" className="text-sm text-red-700">{validation||error}</p>}
      </fieldset>
      <footer className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3 text-sm font-semibold">
        <button type="button" className="mr-auto text-xs text-slate-600" disabled={working} onClick={reset}>선택 초기화</button>
        <button type="button" className="rounded-md px-4 py-2 hover:bg-slate-100" disabled={working} onClick={close}>취소</button>
        <button disabled={!changed||working||busy} className="rounded-md bg-emerald-800 px-4 py-2 text-white disabled:opacity-40">{working?"적용 중…":"적용"}</button>
      </footer>
    </form>
  </dialog>;
}
