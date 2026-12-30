import {useMemo,useRef,useState} from "react";
import {Languages,X} from "lucide-react";
import {useModalFocus} from "./useOfficeFocus";
import {boundaries} from "../adapters/office/docxComments";
import {addWord,defaults,findings,readPreferences,wordKey,type Preferences} from "../adapters/office/docxLanguage";
import type {LanguageSource,RangeDraft} from "../adapters/office/docxLanguageXml";

const field="mt-1 block w-full min-w-0 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-sm disabled:bg-slate-100";
const btn="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm hover:bg-slate-50 disabled:opacity-50";
const primary="rounded-md bg-blue-700 px-3 py-2 text-sm font-semibold text-white disabled:opacity-50";
const note="text-xs leading-5 text-slate-600";
const tabs=["언어","맞춤법","자동 고침"];
const languages=["ko-KR","en-US","en-GB","ja-JP","zh-CN","zh-TW","fr-FR","de-DE","es-ES","ar-SA"];
const box="space-y-3 rounded-lg border border-slate-200 p-3";

function WordList({kind,values,update}:{kind:"dictionary"|"exceptions";values:string[];update:(list:string[])=>void}) {
  const [input,setInput]=useState("");
  const [error,fail]=useState("");
  const dict=kind==="dictionary";
  const label=dict?"사용자 사전":"자동 고침 예외";
  function add() {
    try {update(addWord(values,input));setInput("");fail("");} catch(e) {fail((e as Error).message);}
  }
  return <section className={box} data-command={dict?"docx.674":"docx.678"}>
    <h3 className="font-semibold">{label} · {values.length}</h3>
    <div className="flex items-end gap-2">
      <input className={field+" flex-1"} aria-label={label+" 단어"} placeholder="단어 입력" maxLength={80}
        value={input} onChange={e=>{setInput(e.target.value);fail("");}}
        onKeyDown={e=>{if (e.key==="Enter"&&!e.nativeEvent.isComposing) {e.preventDefault();add();}}}/>
      <button className={btn} onClick={add} disabled={!input.trim()} aria-label={label+" 추가"}>추가</button>
    </div>
    {error&&<p role="alert" className="text-red-700">{error}</p>}
    {!!values.length&&<ul className="flex max-h-32 flex-wrap gap-2 overflow-auto">
      {values.map(value=><li className="flex min-w-0 items-center gap-1 rounded bg-blue-50 px-2 py-1 text-blue-900" key={value}>
        <span className="break-all">{value}</span>
        <button aria-label={value+" 제거"} data-command={dict?"docx.675":"docx.678"} onClick={()=>{fail("");update(values.filter(w=>w!==value));}}><X size={15}/></button>
      </li>)}
    </ul>}
  </section>;
}

export function DocxLanguagePane({source,scope,memory,close,save}:{
  source:LanguageSource;scope?:string;memory:{current:Preferences|null};close:()=>void;save:(bytes:Uint8Array)=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [tab,view]=useState(0);
  const [docTag,setTag]=useState("");
  const [d,setDraft]=useState(source.draft);
  const hostPackage=typeof __HANABOK_HOST_PACKAGE__!=="undefined"&&__HANABOK_HOST_PACKAGE__;
  const key=hostPackage||!scope?"":"hanabok-office:proofing:v1:"+scope;
  const [prefs,update]=useState<Preferences>(()=>{
    if (hostPackage||!key) return memory.current??defaults;
    try {return readPreferences(localStorage.getItem(key));} catch {return defaults;}
  });
  const [once,ignore]=useState(new Set<string>());
  const [all,ignoreAll]=useState(new Set<string>());
  const [error,fail]=useState("");
  const [status,report]=useState("");
  const issues=useMemo(()=>tab===1?findings(source.rows,prefs.dictionary,once,all):[],[source,tab,prefs.dictionary,once,all]);
  const issue=issues[0];
  const changes=useMemo(()=>tab===2?source.corrections(prefs):[],[source,tab,prefs]);
  const value=source.rows[d.at]?.value??"";
  const points=useMemo(()=>boundaries(value),[value]);
  const range=useMemo(()=>{try {return source.range(d);} catch {return null;}},[source,d]);
  const selection=!!d.language.trim()||d.exclude!=="keep";
  function change(patch:Partial<RangeDraft>) {setDraft({...d,...patch});fail("");}
  function edit(patch:Partial<Preferences>) {update({...prefs,...patch});report("변경한 설정을 저장하세요.");fail("");}
  function persist() {
    try {
      if (!hostPackage&&key) localStorage.setItem(key,JSON.stringify(prefs));
      else memory.current=prefs;
      report(!hostPackage&&key?"이 기기의 사용자 설정을 저장했습니다.":"현재 편집기에서 사용할 설정을 저장했습니다.");
      fail("");
    } catch {fail("이 기기에 사용자 설정을 저장할 수 없습니다.");}
  }
  function copy() {
    try {save(tab===0?source.save(docTag,d):source.apply(prefs));}
    catch(e) {fail((e as Error).message);}
  }
  function selectText(target:HTMLTextAreaElement) {
    const {selectionStart:a,selectionEnd:b}=target;
    if (b<=a) return;
    const from=points.findIndex(n=>n>a)-1,to=points.findIndex(n=>n>=b);
    if (from>=0&&to>from&&(from!==d.from||to!==d.to)) change({from,to});
  }
  return <dialog ref={dialog} aria-label="언어 검사" onCancel={e=>{e.preventDefault();close();}}
    onKeyDown={e=>e.stopPropagation()} className="my-0 mr-0 ml-auto h-[100dvh] max-h-[100dvh] w-[27rem] max-w-full bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/10">
    <div className="flex h-full flex-col">
      <header className="flex items-center gap-2 px-4 py-4 text-blue-950">
        <Languages size={20}/><h2 className="flex-1 text-base font-semibold">언어 검사</h2>
        <button aria-label="언어 검사 닫기" onClick={close}><X size={18}/></button>
      </header>
      <div role="group" aria-label="검토 도구" className="mx-4 grid grid-cols-3 gap-1 rounded-lg bg-slate-100 p-1">
        {tabs.map((label,i)=><button key={label} data-initial-focus={i===0?true:undefined} aria-pressed={tab===i}
          className={"rounded-md px-1 py-2 font-semibold "+(tab===i?"bg-white text-blue-800 shadow-sm":"text-slate-600")}
          onClick={()=>{view(i);fail("");}}>{label}</button>)}
      </div>
      <section className="min-h-0 flex-1 space-y-4 overflow-y-auto p-4">
        {tab===0&&<>
          <datalist id="hb-language-tags">{languages.map(tag=><option key={tag} value={tag}/>)}</datalist>
          <section className={box}>
            <label className="block font-semibold">문서 기본 언어
              <input className={field} list="hb-language-tags" data-command="docx.671" value={docTag}
                placeholder={source.language||"예) ko-KR"} onChange={e=>{setTag(e.target.value);fail("");}}/>
            </label>
            <p className={note}>현재 {source.language||"미지정"} · 직접 지정한 글자의 언어는 유지합니다.</p>
          </section>
          <section className={box}>
            <h3 className="font-semibold">선택 텍스트</h3>
            <label className="block">본문 문단
              <select aria-label="본문 문단" className={field} value={d.at} onChange={e=>{
                const at=Number(e.target.value);
                change({at,from:0,to:at<0?0:boundaries(source.rows[at].value).length-1});
              }}>
                <option value="-1">문단 선택</option>
                {source.labels.map((label,i)=><option key={i} value={i} disabled={!source.rows[i].enabled}>{label}</option>)}
              </select>
            </label>
            {value&&<>
              <textarea aria-label="선택할 본문" className={field} rows={3} readOnly value={value} onSelect={e=>selectText(e.currentTarget)}/>
              <div className="flex gap-3">
                <label className="min-w-0 flex-1">시작 글자<input className={field} type="number" min={1} max={points.length-1}
                  value={d.from+1||""} onChange={e=>change({from:Number(e.target.value)-1})}/></label>
                <label className="min-w-0 flex-1">끝 글자<input className={field} type="number" min={1} max={points.length-1}
                  value={d.to||""} onChange={e=>change({to:Number(e.target.value)})}/></label>
              </div>
              {range?<div className="rounded-md bg-blue-50 p-3 text-blue-950">
                <p className="max-h-20 overflow-auto whitespace-pre-wrap break-all" aria-label="선택한 글자">{range.value}</p>
                <p className="mt-1 text-xs">{range.language} · {range.proof}</p>
              </div>:<p role="alert" className="text-red-700">글자 범위를 확인하세요.</p>}
            </>}
            <label className="block">선택 언어
              <input className={field} disabled={!value} data-command="docx.672" list="hb-language-tags" value={d.language}
                placeholder="기존 언어 유지" onChange={e=>change({language:e.target.value})}/>
            </label>
            <label className="block">맞춤법 검사
              <select className={field} aria-label="맞춤법 검사" disabled={!value} data-command="docx.673" value={d.exclude}
                onChange={e=>change({exclude:e.target.value as RangeDraft["exclude"]})}>
                <option value="keep">기존 설정 유지</option><option value="yes">검사 제외</option><option value="no">검사 포함</option>
              </select>
            </label>
          </section>
          <p className={note}>본문에서 선택한 글자를 사용하거나 여기서 문단과 글자 범위를 지정하세요. 언어는 ko-KR, en-US 등으로 입력합니다.</p>
        </>}
        {tab===1&&<>
          <section className={box}>
            <h3 className="font-semibold">확인할 단어 · {issues.length}건</h3>
            {issue?<div className="space-y-3">
              <p className={note}>{issue.at+1}문단 · {issue.suggestion?"제안 "+issue.suggestion:"문서의 맞춤법 표시"}</p>
              <p className="break-all rounded-md bg-slate-50 p-3 leading-6">
                {source.rows[issue.at].value.slice(Math.max(0,issue.start-32),issue.start)}
                <mark className="rounded bg-amber-100 px-1 font-semibold text-amber-950">{issue.word}</mark>
                {source.rows[issue.at].value.slice(issue.end,issue.end+32)}
              </p>
              <div className="flex flex-wrap gap-2">
                <button className={btn} data-command="docx.676" onClick={()=>ignore(new Set(once).add(issue.key))}>한 번 무시</button>
                <button className={btn} data-command="docx.677" onClick={()=>ignoreAll(new Set(all).add(wordKey(issue.word)))}>모두 무시</button>
                <button className={btn} onClick={()=>{try {edit({dictionary:addWord(prefs.dictionary,issue.word)});} catch(e){fail((e as Error).message);}}}>사전에 추가</button>
              </div>
            </div>:<p>확인할 단어가 없습니다.</p>}
            {!!(once.size||all.size)&&<button className="text-blue-800 underline" onClick={()=>{ignore(new Set());ignoreAll(new Set());}}>무시한 단어 다시 검사</button>}
          </section>
          <WordList kind="dictionary" values={prefs.dictionary} update={dictionary=>edit({dictionary})}/>
          <p className={note}>일반 본문의 문서 맞춤법 표시와 내장 한·영 오타 목록을 확인합니다. 무시는 이 창을 닫을 때까지 유지됩니다.</p>
        </>}
        {tab===2&&<>
          <section className={box}>
            <label className="flex items-center gap-2"><input type="checkbox" data-command="docx.679" checked={prefs.quotes}
              onChange={e=>edit({quotes:e.target.checked})}/>스마트 따옴표</label>
            <label className="flex items-center gap-2"><input type="checkbox" data-command="docx.680" checked={prefs.capitals}
              onChange={e=>edit({capitals:e.target.checked})}/>영문 문장 첫 글자 대문자</label>
          </section>
          <WordList kind="exceptions" values={prefs.exceptions} update={exceptions=>edit({exceptions})}/>
          <section className={box}>
            <h3 className="font-semibold">고칠 문단 · {changes.length}개</h3>
            {changes.slice(0,10).map(c=><div key={c.at} className="break-all rounded-md bg-slate-50 p-3">
              <p className={note}>{c.at+1}문단 · 변경 전</p><p>{c.before}</p>
              <p className={note+" mt-2"}>변경 후</p><p className="text-blue-900">{c.after}</p>
            </div>)}
            {changes.length>10&&<p>앞 10개 문단만 표시합니다.</p>}
            <p className={note}>검사 제외 범위와 예외 단어는 유지합니다. 자동 고침은 사본을 저장할 때 일반 본문에 적용됩니다.</p>
          </section>
        </>}
      </section>
      <footer className="space-y-2 border-t border-slate-200 p-4">
        {error&&<p role="alert" className="text-red-700">{error}</p>}
        {status&&tab!==0&&<p role="status" className={note}>{status}</p>}
        <div className="flex flex-wrap justify-end gap-2">
          <button className={btn} onClick={close}>닫기</button>
          {tab!==0&&<button className={btn} onClick={persist}>설정 저장</button>}
          {tab===0&&<button className={primary} disabled={selection?!range:!docTag.trim()} onClick={copy}>언어 사본 저장</button>}
          {tab===2&&<button className={primary} disabled={!changes.length} onClick={copy}>자동 고침 사본 저장</button>}
        </div>
      </footer>
    </div>
  </dialog>;
}
