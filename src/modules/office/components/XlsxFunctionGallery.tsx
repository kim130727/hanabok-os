import {phoneticCells} from "../adapters/office/xlsxPhonetics.js";
import {useEffect,useMemo,useRef,useState} from "react";
import {Calculator,X} from "lucide-react";
import {useModalFocus} from "./useOfficeFocus";
import {argumentHelp,integerFunctions,roundingFunctions,trigFunctions,hyperbolicFunctions,matrixFunctions,textFunctions,splitFunctions,legacyFunctions,calendarFunctions,referenceFunctions,arrayFunctions,lambdaFunctions,informationFunctions,statisticsFunctions,quantileFunctions,readModeCount,arrayReadRange,readArrayKinds,needsTextCell,splitSource,readSplitSource,type Api,atanhBoundary,type Entry,type Phonetics,mathPlan,type Destination} from "../adapters/office/xlsxIntegerFunctions";

const groups=[{title:"정수·제곱",items:integerFunctions},{title:"반올림·조합",items:roundingFunctions},
  {title:"삼각·로그",items:trigFunctions},{title:"쌍곡선",items:hyperbolicFunctions},
  {title:"난수·행렬",items:matrixFunctions},{title:"문자 변환",items:textFunctions},{title:"문자 분리",items:splitFunctions},{title:"바이트·패턴",items:legacyFunctions},
  {title:"달력",items:calendarFunctions},{title:"참조 정보",items:referenceFunctions},{title:"배열",items:arrayFunctions},{title:"람다",items:lambdaFunctions},
  {title:"정보 검사",items:informationFunctions},{title:"기술 통계",items:statisticsFunctions},{title:"분위수",items:quantileFunctions}];
const btn="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm hover:bg-slate-50 disabled:opacity-50";
export function XlsxFunctionGallery({api,dest,bytes,close,apply}:{
  api:Api;dest:Destination;bytes:Uint8Array|null;close:()=>void;apply:(entry:Entry,args:string,replace:boolean,phonetics?:Phonetics)=>Promise<string>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [entry,pick]=useState<Entry>(integerFunctions[0]);
  const [args,change]=useState<string>(entry.example);
  const [replace,confirm]=useState(false);
  const [error,fail]=useState("");
  const [busy,wait]=useState(false);
  const [result,finish]=useState("");
  const group=groups.find(g=>g.items.some(item=>item===entry))!;
  let inputHint="예시를 수정하세요. 같은 시트의 셀 주소나 숫자를 쉼표로 구분합니다.";
  if (group.items===textFunctions||group.items===splitFunctions||group.items===legacyFunctions)
    inputHint="문자열은 큰따옴표로 묶고 문자열 안의 큰따옴표는 두 번 입력하세요.";
  if (group.items===calendarFunctions) {
    if (entry.arity==="timeText") inputHint='시각은 "12:30" 같은 문자열이나 셀 주소로 입력하세요.';
    else if (entry.arity==="dateText") inputHint='날짜는 "2024-02-29" 같은 문자열이나 셀 주소로 입력하세요.';
    else inputHint='날짜는 일련번호, "2024-02-29" 같은 문자열 또는 셀 주소로 입력하세요.';
  }
  if (group.items===referenceFunctions) {
    inputHint="다른 시트는 '월별 집계'!A1처럼 시트 이름을 붙여 입력하세요.";
    if (entry.arity==="address") inputHint='고정 방식 1은 행·열, 2는 행, 3은 열을 고정합니다. 4는 상대 주소입니다. FALSE를 쓰면 R1C1로 표시합니다.';
    if (entry.arity==="areas") inputHint="A1:B3, D1:D3처럼 영역을 쉼표로 구분하세요.";
    if (entry.arity==="sheet") inputHint='시트 이름은 "월별 집계"처럼 큰따옴표로 묶으세요.';
    if (entry.arity==="sheets") inputHint="시트 구간은 '1월:3월'!A1처럼 입력하세요. 양 끝 시트를 포함합니다.";
    if (entry.arity==="hyperlink") inputHint='주소는 큰따옴표로 묶으세요. HTTPS와 #A1 같은 문서 내부 위치만 지원합니다.';
  }
  const isArray=group.items===arrayFunctions;
  if (isArray) {
    inputHint="같은 시트의 범위를 사용하세요.";
    if (entry.arity==="slice") inputHint="음수는 끝에서 셉니다. 열만 지정할 때는 행 수를 비우세요.";
    if (entry.arity==="chooseAxis") inputHint="첫 번호는 1, 마지막은 -1입니다. 같은 번호를 반복할 수 있습니다.";
    if (entry.arity==="flatten") inputHint="0 전체 · 1 빈 셀 제외 · 2 오류 제외 · 3 둘 다 제외 · TRUE는 열 우선";
    if (entry.arity==="wrap"||entry.arity==="expand") inputHint='채울 값을 생략하면 #N/A를 표시합니다. 문자열은 큰따옴표로 묶으세요.';
    if (entry.arity==="stack") inputHint="범위를 쉼표로 구분하세요. 열 수가 다르면 부족한 자리를 #N/A로 채웁니다.";
  }
  const isLambda=group.items===lambdaFunctions;
  const lambdaGrid=isLambda&&!["REDUCE","LAMBDA","ISOMITTED","LET"].includes(entry.name);
  if (isLambda) {
    inputHint="영문 이름과 사칙연산, IF, ABS, INT, ROUND, MOD, MIN, MAX를 사용하세요.";
    if (entry.arity==="stack") inputHint="범위의 높이가 다르면 부족한 자리를 #N/A로 채웁니다.";
    if (entry.arity==="fold") inputHint="최대 64셀 · 첫 매개변수는 누적값, 두 번째는 현재 값입니다.";
    if (entry.arity==="axis") inputHint="SUM, MAX, MIN, AVERAGE, COUNT, COUNTA, PRODUCT, SUMSQ 중 하나를 사용하세요.";
    if (entry.arity==="omitted") inputHint='두 번째 자리를 비우면 TRUE입니다. 0, "" 또는 빈 셀 주소는 FALSE입니다.';
    if (entry.arity==="recursion") inputHint="0~32 정수 · *는 팩토리얼, +는 1부터의 합입니다.";
    if (entry.arity==="shadow") inputHint="안쪽 값 식은 바깥 이름을, 안쪽 계산식은 새 이름을 사용합니다.";
  }
  if (group.items===informationFunctions) {
    inputHint='텍스트는 "123"처럼 큰따옴표로 묶으세요. 오류는 #N/A처럼 그대로 입력합니다.';
    if (entry.arity==="cellInfo") inputHint='"address", "row", "col", "contents", "type", "format", "color", "parentheses", "prefix", "protect" 중 하나를 사용하세요.';
    if (entry.arity==="environment") inputHint='"recalc" 계산 모드 · "numfile" 시트 수 · "origin" 시작 위치. 표시 언어와 실행 환경에 따라 결과가 다릅니다.';
    if (entry.arity==="formulaCheck") inputHint="수식 결과가 오류여도 수식이 있으면 TRUE입니다.";
    if (entry.arity==="refCheck") inputHint='A2는 참조이고 "A2"는 텍스트입니다.';
    if (entry.arity==="parity") inputHint="논리값은 #VALUE!를 반환하고 빈 셀은 0으로 계산합니다.";
    if (entry.arity==="errorType") inputHint="1 #NULL! · 2 #DIV/0! · 3 #VALUE! · 4 #REF! · 5 #NAME? · 6 #NUM! · 7 #N/A";
  }
  if (group.items===statisticsFunctions) {
    inputHint="숫자와 범위를 쉼표로 구분하세요. 참조 범위의 빈 셀, 텍스트, 논리값은 제외합니다.";
    if (entry.name==="AVERAGEA") inputHint="참조 범위에서 TRUE는 1, FALSE와 텍스트는 0으로 계산하고 빈 셀은 제외합니다.";
    if (entry.name==="GEOMEAN"||entry.name==="HARMEAN") inputHint="숫자에 0이나 음수가 포함되면 #NUM!입니다.";
    if (entry.name==="TRIMMEAN") inputHint="비율은 0.2 또는 20%처럼 입력하세요. 제외할 개수는 짝수로 내림합니다.";
    if (entry.name==="KURT") inputHint="숫자가 4개 미만이거나 표준편차가 0이면 #DIV/0!입니다.";
    if (entry.name==="SKEW"||entry.name==="SKEW.P") inputHint="숫자가 3개 미만이거나 표준편차가 0이면 #DIV/0!입니다.";
    if (entry.name==="STANDARDIZE") inputHint="표준편차는 0보다 커야 합니다. 각 인수에 숫자나 셀 주소를 입력하세요.";
  }
  const modes=entry.arity==="modes";
  if (group.items===quantileFunctions) {
    inputHint="참조 범위에서 TRUE는 1, FALSE와 텍스트는 0으로 계산하고 빈 셀은 제외합니다.";
    if (entry.arity==="percentile") inputHint="0.25 또는 25%처럼 입력하세요. 데이터 수에 따라 양 끝에서 #NUM!이 발생할 수 있습니다.";
    if (entry.arity==="percentRank") inputHint="자릿수는 기본 3입니다. 범위를 벗어난 값은 #N/A입니다.";
    if (entry.name==="QUARTILE.INC") inputHint="0 최솟값 · 1 제1사분위수 · 2 중앙값 · 3 제3사분위수 · 4 최댓값";
    if (entry.name==="QUARTILE.EXC") inputHint="1 제1사분위수 · 2 중앙값 · 3 제3사분위수";
    if (entry.arity==="rankAvg") inputHint="0 또는 생략은 내림차순, 1은 오름차순입니다.";
    if (modes) inputHint="반복되는 숫자가 없으면 #N/A입니다. 결과는 처음 나타난 순서로 한 열에 표시합니다.";
  }
  const address=dest.target.range.a1;
  const phonetics=useMemo(()=>{
    if (entry.name!=="PHONETIC"||!bytes) return;
    try {return phoneticCells(bytes,dest.name);}
    catch {return null;}
  },[entry.name,bytes,dest.name]);
  const ref=needsTextCell(entry)?splitSource(args):null;
  const rangeRef=arrayReadRange(entry,args);
  const modeArgs=modes?args:null;
  const key=modeArgs!==null?"modes:"+modeArgs:ref?"text:"+ref:rangeRef?"range:"+rangeRef:null;
  const [source,setSource]=useState<{key:string;text?:string;kinds?:string[][]|number;error?:string}>();
  useEffect(()=>{
    if (!key) return;
    let active=true;
    const timer=setTimeout(()=>{
      const pending=modeArgs!==null?readModeCount(api,dest,modeArgs).then(kinds=>({key,kinds})):
        rangeRef?readArrayKinds(api,dest,rangeRef).then(kinds=>({key,kinds})):
        readSplitSource(api,dest,ref!).then(text=>({key,text}));
      pending.then(data=>{if (active) setSource(data);})
        .catch(e=>{if (active) setSource({key,error:e.message});});
    },150);
    return ()=>{active=false;clearTimeout(timer);};
  },[key,ref,rangeRef,modeArgs,api,dest]);
  let formula="",invalid="",range=address,first="";
  try {
    if (phonetics===null) throw Error("발음 정보를 읽을 수 없습니다.");
    if (key&&source?.key!==key) throw Error("입력 셀을 확인하고 있습니다.");
    if (key&&source?.error) throw Error(source.error);
    const plan=mathPlan(entry,args,address,phonetics,ref?source?.text:undefined,dest,rangeRef||modes?source?.kinds:undefined);
    formula=plan.formula;range=plan.range;first=plan.formulas[0][0];
  } catch(e) {invalid=(e as Error).message;}
  function select(item:Entry) {
    pick(item);change(item.example);confirm(false);fail("");
  }
  async function submit() {
    if (busy||result||invalid||dest.occupied&&!replace) return;
    wait(true);fail("");
    try {finish(await apply(entry,args,replace,phonetics??undefined));}
    catch(e) {fail((e as Error).message);}
    finally {wait(false);}
  }
  return <dialog ref={dialog} aria-label="함수 모음" onCancel={e=>{e.preventDefault();if (!busy) close();}}
    onKeyDown={e=>e.stopPropagation()} className="m-auto max-h-[94dvh] w-[31rem] max-w-[96vw] rounded-xl bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/20">
    <form className="flex max-h-[94dvh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 p-4 text-emerald-900">
        <Calculator size={20}/><h2 className="flex-1 text-base font-semibold">함수 모음</h2>
        <button type="button" aria-label="창 닫기" disabled={busy} onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto p-4">
        <p className="break-all">결과 셀 <strong className="ml-1 text-emerald-900">{dest.name} · {address}</strong></p>
        <div role="group" aria-label="함수 종류" className="grid grid-cols-3 gap-1 rounded-lg bg-slate-100 p-1 sm:grid-cols-4">
          {groups.map(g=><button type="button" key={g.title} aria-pressed={group===g} disabled={busy||!!result}
            className={"flex-1 rounded-md py-1.5 text-xs font-semibold sm:text-sm "+(group===g?"bg-white text-emerald-900 shadow-sm":"text-slate-600")}
            onClick={()=>{if (group!==g) select(g.items[0]);}}>{g.title}</button>)}
        </div>
        <div role="group" aria-label={group.title+" 함수"} className="grid grid-cols-2 gap-1.5">
          {group.items.map((item,i)=><button key={item.name} type="button" data-command={item.id} data-initial-focus={i===0||undefined}
            className={"rounded-md border px-1 py-2 text-left text-xs sm:px-2 sm:text-sm font-semibold "+(entry===item?
              "border-emerald-700 bg-emerald-50 text-emerald-900":"border-slate-200 hover:bg-slate-50")}
            aria-pressed={entry===item} disabled={busy||!!result} onClick={()=>select(item)}
            onKeyDown={e=>{
              const step=({ArrowRight:1,ArrowLeft:-1,ArrowUp:-2,ArrowDown:2} as Record<string,number>)[e.key];
              if (!step) return;
              e.preventDefault();
              const count=group.items.length;
              // Wrap vertical navigation within the current column even with an odd last row.
              const columnSize=Math.ceil((count-i%2)/2)*2;
              const span=Math.abs(step)===2?columnSize:count;
              const next=(i+step+span)%span;
              e.currentTarget.parentElement!.querySelectorAll("button")[next].focus();
              select(group.items[next]);
            }}>{item.name}</button>)}
        </div>
        <div className="space-y-1.5">
          <p className="font-semibold">{entry.description}</p>
          {(entry.name==="CODE"||entry.name==="CHAR")&&<p className="text-xs text-amber-800">한국어 Windows 기준입니다. 셀 참조의 한글 코드는 Excel과 다를 수 있습니다.</p>}
          {(isArray||lambdaGrid||modes)&&<p className="text-xs text-amber-800">결과 범위는 입력 시 고정됩니다. 크기가 바뀌면 다시 입력하세요.</p>}
          {entry.arity==="address"&&<p className="text-xs">행 1~1,048,576 · 열 1~16,384 · 기본값은 절대 주소와 A1 방식입니다.</p>}
          {entry.arity==="sheets"&&<p className="text-xs">숨겨진 시트도 셉니다.</p>}
          {group.items===calendarFunctions&&<div className="space-y-1 text-xs text-slate-600">
            {(entry.arity==="workday"||entry.arity==="networkDays")&&<p>주말은 번호 또는 월~일 순서의 문자열입니다. "0000011"은 토·일 휴무입니다.</p>}
            {entry.arity==="yearBasis"&&<p>0 미국식 30/360 · 1 실제 일수 · 2 실제/360 · 3 실제/365 · 4 유럽식 30/360</p>}
            {entry.arity==="week"&&<p>1 일요일 시작 · 2 월요일 시작 · 21 ISO 주차</p>}
            <p>계산 결과는 숫자입니다. 날짜와 시각은 선택한 셀의 표시 형식을 따릅니다.</p>
          </div>}
          {group.items===legacyFunctions&&!needsTextCell(entry)&&<p className="text-xs text-slate-600">한국어 Excel 기준입니다. 두 바이트 문자를 중간에서 자르면 공백이 표시됩니다.</p>}
          {entry.arity.startsWith("regex")&&<p className="text-xs">패턴은 큰따옴표로 묶으세요. 대소문자 옵션 1은 구분하지 않습니다. 그룹 반복과 역참조는 지원하지 않습니다.</p>}
          {entry.arity==="regexExtract"&&<p className="text-xs">0 첫 일치 · 1 전체 일치 · 2 첫 일치의 캡처 그룹 · 최대 32열</p>}
          {entry.arity==="language"&&<p className="text-xs">한국어·일본어·중국어와 일부 영어 표현을 추정합니다. 불명확하면 #N/A를 표시합니다.</p>}
          {ref&&entry.arity!=="split"&&<p className="text-xs text-amber-800">참조 원문과 결과를 수식에 포함합니다. 원문 변경 후 #N/A가 표시되면 다시 입력하세요.</p>}
          {entry.arity==="split"&&<p className="text-xs text-amber-800">결과 범위는 입력 시 고정됩니다. 크기가 바뀌면 다시 입력하세요.</p>}
          {(entry.arity==="side"||entry.arity==="split")&&<p className="text-xs">일치 모드 1은 대소문자를 무시합니다. 선택 인수는 쉼표로 건너뛸 수 있습니다.</p>}
          {entry.name==="PHONETIC"&&<p className="text-xs text-amber-800">발음 정보가 있으면 원문과 발음이 수식에 포함될 수 있습니다.</p>}
          {entry.name==="ATANH"&&<p data-command="xlsx.440" aria-live="polite" className="text-xs text-amber-800">{atanhBoundary(args)}</p>}
          {entry.arity==="radians"&&<p className="text-xs text-amber-800">각도가 매우 크거나 분모가 0에 가까우면 Excel과 근삿값이 다를 수 있습니다.</p>}
          {entry.arity!=="none"&&<><label className="block text-xs text-slate-600">인수 · {argumentHelp[entry.arity]}
            <input aria-label="함수 인수" autoComplete="off" spellCheck={false} disabled={busy||!!result}
              className="mt-1 block w-full rounded-md border border-slate-300 p-2 font-mono text-sm text-slate-900"
              value={args} onChange={e=>{change(e.target.value);fail("");}}/>
          </label>
          <p className="text-xs leading-5 text-slate-500">{inputHint}</p></>}
        </div>
        {!!formula&&!isLambda&&entry.arity!=="language"&&!formula.startsWith(entry.name+"(")&&<p className="text-xs text-emerald-800">Excel과 같은 결과를 위해 아래 수식으로 입력합니다.</p>}
        {!!formula&&formula.length>160?<details><summary className="cursor-pointer">저장할 수식 보기</summary><code className="block break-all">{formula}</code></details>:!!formula&&<code className="block break-all rounded-md bg-slate-100 p-3 text-sm">={formula}</code>}
        {(range!==address||(isArray||isLambda||modes||entry.arity==="split")&&!!formula||entry.arity.startsWith("regex")&&!!formula)&&<div className="space-y-1 text-xs text-emerald-900">
          <p>결과 범위 <strong>{range}</strong>{range!==address&&" · 셀마다 수식을 넣습니다."}</p>
          {(isArray||isLambda||modes||needsTextCell(entry))?<details><summary className="cursor-pointer">첫 셀 수식 보기</summary><code className="block break-all">={first}</code></details>:<p className="break-all">첫 셀 수식 <code>={first}</code></p>}
          {range!==address&&<p>첫 셀 외에 기존 내용이 있으면 입력을 중단합니다.</p>}
        </div>}
        {dest.occupied&&!result&&<label className="flex items-start gap-2 rounded-md bg-amber-50 p-3 text-amber-950">
          <input type="checkbox" checked={replace} disabled={busy} onChange={e=>confirm(e.target.checked)}/>
          <span className="min-w-0 break-all">기존 내용 바꾸기 · {(dest.cell.formula?"="+dest.cell.formula:dest.cell.displayText).slice(0,100)}</span>
        </label>}
        {(invalid||error)&&<p role="alert" className="text-red-700">{invalid||error}</p>}
        {result&&<p role="status" className="break-all font-semibold text-emerald-800">{result}</p>}
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className={btn} disabled={busy} onClick={close}>{result?"닫기":"취소"}</button>
        {!result&&<button className="rounded-md bg-emerald-700 px-4 py-2 font-semibold text-white disabled:opacity-50"
          type="submit" disabled={busy||!!invalid||dest.occupied&&!replace}>{busy?"입력 중…":"수식 넣기"}</button>}
      </footer>
    </form>
  </dialog>;
}
