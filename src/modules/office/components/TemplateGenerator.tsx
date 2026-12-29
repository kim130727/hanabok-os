import { useModalFocus } from "./useOfficeFocus";
import { useRef, useState } from "react";
import { LayoutTemplate } from "lucide-react";
import { buildBoundOfficeBinary, prepareTemplateBindings, type BuildBoundParams } from "../adapters/office/templateBinder";

const kinds={text:"텍스트",date:"날짜",currency_krw:"원화",number:"정수"};
type Field={label:string;target:string;kind:keyof typeof kinds;value:string;fallback:string;required:boolean};
const initial:Field[]=[
  {label:"행사명",target:"EventName",kind:"text",value:"",fallback:"",required:true},
  {label:"일자",target:"EventDate",kind:"date",value:"",fallback:"",required:false},
  {label:"예산",target:"Budget",kind:"currency_krw",value:"",fallback:"0",required:false},
];
const input="min-w-0 w-full bg-white border border-slate-300 rounded px-2 py-2 text-sm";
const button="rounded border border-slate-300 bg-white px-3 py-2 font-semibold hover:bg-slate-50";
const commands={XLSX:"core.227",DOCX:"core.228",PPTX:"core.229"};

function download(name:string,blob:Blob){
  const link=document.createElement("a");
  link.href=URL.createObjectURL(blob);
  link.download=name;
  link.click();
  setTimeout(()=>URL.revokeObjectURL(link.href),30000);
}

export function TemplateGenerator(){
  const dialog=useRef<HTMLDialogElement>(null);
  const [open,setOpen]=useState(false);
  useModalFocus(dialog,open);
  const [fields,setFields]=useState(initial);
  const [type,setType]=useState<keyof typeof commands>("DOCX");
  const [title,setTitle]=useState("행사 계획서");
  const [busy,setBusy]=useState(false);
  const [error,setError]=useState("");
  const [report,setReport]=useState<ReturnType<typeof prepareTemplateBindings>["report"]>();
  function clear(){setReport(undefined);setError("");}
  function change(index:number,patch:Partial<Field>){
    setFields(rows=>rows.map((row,i)=>i===index?{...row,...patch}:row));
  }
  async function generate(){
    clear();
    setBusy(true);
    try {
      if(!title.trim()) throw new Error("문서 제목을 입력하세요.");
      const params:BuildBoundParams={docType:type,documentTitle:title.trim(),templateName:title.trim(),
        churchName:"하나복오피스",schemaJson:{type:"object",properties:{},required:[]},bindingsJson:{},dataJson:{}};
      fields.forEach((row,i)=>{
        const key="field_"+(i+1);
        if(!row.label.trim() || !row.target.trim()) throw new Error((i+1)+"번째 항목의 이름과 연결 대상을 입력하세요.");
        params.schemaJson.properties[key]={title:row.label.trim(),
          type:row.kind==="number"||row.kind==="currency_krw"?"integer":"string",
          format:row.kind==="date"?"date":undefined,default:row.fallback};
        if(row.required) params.schemaJson.required!.push(key);
        params.bindingsJson[key]={target:row.target.trim(),format:row.kind==="date"?"date_ko":row.kind};
        params.dataJson[key]=row.value;
      });
      const result=await buildBoundOfficeBinary(params);
      if(!result.bytes) throw new Error("문서를 만들지 못했습니다.");
      download(title.trim()+"."+type.toLowerCase(),new Blob([new Uint8Array(result.bytes)]));
      setReport(result.report);
    } catch(e){setError(e instanceof Error?e.message:"바인딩 실패");}
    finally{setBusy(false);}
  }
  return <>
    <button type="button" className={button+" inline-flex items-center gap-1 text-xs"} data-command-id="core.221"
      onClick={()=>setOpen(true)}><LayoutTemplate size={15}/>템플릿 작성</button>
    <dialog ref={dialog} aria-label="템플릿 작성" className="m-auto rounded-xl w-full max-w-3xl max-h-[90vh] text-left overflow-auto p-4 bg-white text-slate-800 backdrop:bg-slate-950/40"
      onCancel={e=>{e.preventDefault();if(!busy)setOpen(false);}}>
      <form onChange={clear} onSubmit={e=>{e.preventDefault();void generate();}} className="space-y-3 text-xs">
        <div className="flex justify-between items-center">
          <h2 className="font-bold text-base text-blue-950">템플릿 작성</h2>
          <button type="button" className={button} disabled={busy} onClick={()=>setOpen(false)}>닫기</button>
        </div>
        <p>현재 창에서 새 파일을 만듭니다. 입력값이 비어 있으면 기본값을 사용합니다.</p>
        <fieldset disabled={busy} className="space-y-3 min-w-0">
          <div className="flex gap-2">
            <label className="flex-1 min-w-0">문서 제목<input className={input} value={title} onChange={e=>setTitle(e.target.value)}/></label>
            <label>파일 형식<select className={input} value={type} onChange={e=>setType(e.target.value as keyof typeof commands)}>
              {Object.entries(commands).map(([name,id])=><option key={name} data-command-id={id}>{name}</option>)}
            </select></label>
          </div>
          <p>{type==="DOCX"?"콘텐츠 컨트롤 태그":type==="PPTX"?"슬라이드 자리표시자":"이름 범위 또는 셀 주소"}를 연결 대상으로 지정하세요.</p>
          {fields.map((row,i)=>{
            const editor=row.kind==="date"?"date":row.kind==="text"?"text":"number";
            return <fieldset key={i} aria-label={(i+1)+"번째 필드"} className="grid grid-cols-2 sm:grid-cols-3 gap-2 min-w-0 p-3 bg-slate-50 rounded-lg">
              <label>필드 이름<input className={input} value={row.label} onChange={e=>change(i,{label:e.target.value})}/></label>
              <label>연결 대상<input className={input} value={row.target} onChange={e=>change(i,{target:e.target.value})}/></label>
              <label>표시 형식<select className={input} value={row.kind} onChange={e=>change(i,{kind:e.target.value as Field["kind"],fallback:"",value:""})}>
                {Object.entries(kinds).map(([k,v],n)=><option key={k} value={k} data-command-id={n?"core."+(223+n):undefined}>{v}</option>)}
              </select></label>
              <label data-command-id="core.223">기본값<input className={input} type={editor} value={row.fallback} onChange={e=>change(i,{fallback:e.target.value})}/></label>
              <label>입력값<input className={input} type={editor} value={row.value} onChange={e=>change(i,{value:e.target.value})}/></label>
              <div className="flex flex-wrap gap-2 items-center justify-between">
                <label className="flex gap-1" data-command-id="core.222"><input type="checkbox" checked={row.required} onChange={e=>change(i,{required:e.target.checked})}/>필수</label>
                <button type="button" disabled={fields.length===1} onClick={()=>{clear();setFields(fields.filter((_,n)=>i!==n));}}>삭제</button>
              </div>
            </fieldset>;
          })}
          <div className="flex gap-2 justify-between">
            <button className={button} type="button" onClick={()=>{clear();setFields([...fields,{...initial[0],label:"",target:"",required:false}]);}}>필드 추가</button>
            <button type="submit" className="bg-blue-900 text-white px-4 py-2 rounded font-semibold">{busy?"생성 중":"문서 생성 및 다운로드"}</button>
          </div>
        </fieldset>
        {error && <p role="alert" className="text-rose-700">{error}</p>}
        {report && <section aria-label="바인딩 보고서" data-command-id="core.230" className="space-y-2 break-all">
          <h3 role="status" className="font-bold">바인딩 보고서 · {report.length}개 필드</h3>
          {report.map(row=><p key={row.key}>{row.label} → {row.target} · {row.source==="default"?"기본값":row.source==="input"?"입력값":"비어 있음"} {row.formattedValue}</p>)}
          <button className={button} type="button" onClick={()=>download(title+"-바인딩.json",new Blob([JSON.stringify({title,type,report},null,2)],{type:"application/json"}))}>보고서 다운로드</button>
        </section>}
      </form>
    </dialog>
  </>;
}
