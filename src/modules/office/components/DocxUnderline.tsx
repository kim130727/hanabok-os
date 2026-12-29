import {useRef,useState} from "react";
import {selectedUnderlines} from "../adapters/office/underlineTheme";
import type { DocxEditorRef } from "@betteroffice/docx-react";
import { underlineOptions, underlineRange, type UnderlineStyle } from "../adapters/office/docxUnderline";
import { RibbonMenu } from "./HomeRibbon";

export function DocxUnderline({serialize,api,disabled,mixed,report,copy}:{
  serialize: ()=>Promise<ArrayBuffer | null | undefined>;
  api: DocxEditorRef | null;
  disabled: boolean;
  mixed: boolean;
  report: (error: unknown)=>void;
  copy: (data:Uint8Array)=>void;
}) {
  const [format,setFormat]=useState<UnderlineStyle>();
  const [accent,setAccent]=useState<string>();
  const request=useRef(0);
  const [state,setState]=useState<{mixed:boolean;style:string;color:string}>();
  async function snapshot() {
    const data=await serialize();
    if (!data) throw Error("문서를 읽을 수 없습니다.");
    return new Uint8Array(data);
  }
  async function inspect() {
    setState(undefined);
    setFormat(undefined);
    setAccent(undefined);
    const id=++request.current;
    if (!api || disabled) return;
    try {
      const range=await underlineRange(api);
      const {mixed,style,color}=selectedUnderlines(await snapshot(),range);
      if (request.current===id) setState({mixed,style,color});
    } catch { /* No single text range. Keep the SDK state for the default button. */ }
  }
  async function download() {
    if (!api || disabled) return;
    try {
      const range=await underlineRange(api);
      const bytes=await snapshot();
      const check=await api.readParagraphs({paraIds:[range.paraId],view:"accepted"});
      if (!check.ok || check.version!==range.version) throw Error("문서가 변경되었습니다. 다시 선택하세요.");
      copy(selectedUnderlines(bytes,range).createCopy(format,accent));
    } catch(error) { report(error); }
  }
  return <RibbonMenu label="밑줄 옵션" onShow={()=>void inspect()} className="hb-underline-options" disabled={disabled || !api}>
    <strong data-command="docx.290">{(state?.mixed??mixed)?"혼합 밑줄":"밑줄 형식 · 사본용"}</strong>
    {underlineOptions.map(([id,style,label])=>
      <button type="button" key={id} className="hb-key" aria-label={label} data-command={id}
        aria-pressed={format?format===style:state?.mixed?"mixed":state?.style===style} onClick={e=>{e.stopPropagation();setFormat(style);}}>
        <svg width="58" height="14" viewBox="0 0 58 14" aria-hidden="true" fill="none" stroke="currentColor"
          strokeWidth={style==="thick"?3:1.4} strokeDasharray={style==="dashLong"?"12 4":style==="dotted"?"1.5 3":undefined}>
          {style==="wave" || style==="wavyDouble" ?
            <path d={"M1 5 "+"q3 -5 6 0 t6 0 ".repeat(4)+(style==="wave"?"":"M1 10 "+"q3 -5 6 0 t6 0 ".repeat(4))}/> :
            <path d={style==="double"?"M1 5h54 M1 9h54":style==="words"?"M1 7h21 M31 7h24":"M1 7h54"}/>}
        </svg>{label}
      </button>)}
    <strong>밑줄 테마색 · 강조</strong>
    <div className="hb-underline-themes" data-command="docx.289">
      {[1,2,3,4,5,6].map(n=><button type="button" className="hb-key" key={n}
        aria-label={"강조 "+n+" 밑줄"} title={"강조 "+n}
        aria-pressed={(accent??(state?.mixed?undefined:state?.color))==="accent"+n} onClick={e=>{e.stopPropagation();setAccent("accent"+n);}}>{n}</button>)}
    </div>
    <button type="button" className="hb-key" disabled={!format && !accent}
      onClick={()=>void download()}>밑줄 적용 사본 저장</button>
  </RibbonMenu>;
}
