import {strToU8} from "fflate";
import {openSheet,walk} from "./xlsxRangeParts.js";
import {rectangle} from "./xlsxRangeEdit.js";
import {address,escapeText} from "./xlsxPasteParts.js";
import {scan,transferCells,copyContent,recalculate,saveChanges} from "./xlsxCellTransfer.js";
import {uses1904} from "./xlsxDates.js";

export const fillModes=[
  ["values","값만 복사"],["formats","서식만 복사"],["extend","서식 제외"],["custom","사용자 목록"],
  ["days","요일"],["months","월 이름"],["quarters","분기 숫자"],["growth","증가율 계열"],
  ["workdays","날짜 근무일"],["interpolate","중간값 보간"]
];
const days=["일월화수목금토".split(""),[..."일월화수목금토"].map(d=>d+"요일"),
  "Sunday Monday Tuesday Wednesday Thursday Friday Saturday".split(" ")];
const months=[Array.from({length:12},(_,i)=>(i+1)+"월"),
  "January February March April May June July August September October November December".split(" ")];
const quarters=[["1","2","3","4"],["1분기","2분기","3분기","4분기"],["Q1","Q2","Q3","Q4"]];
const label=p=>address(p.row,p.col);
const mod=(x,n)=>(x%n+n)%n;

export function fillPlan({source:input,end,mode,list,rate}) {
  if (!fillModes.some(([key])=>key===mode)) throw Error("채우기 옵션을 선택하세요.");
  const source=rectangle(input),stop=rectangle(end);
  if (stop.count!==1) throw Error("끝 셀은 한 개만 지정하세요.");
  const {top,left,right,bottom,count}=source;
  const vertical=left===right && stop.left===left;
  if (!vertical && !(top===bottom && stop.top===top))
    throw Error("원본과 끝 셀은 같은 행이나 열에 있어야 합니다.");
  const sign=stop.top<top || stop.left<left?-1:1;
  const distance=vertical?(sign>0?stop.top-bottom:top-stop.top):(sign>0?stop.left-right:left-stop.left);
  if (distance<1) throw Error("원본 범위 밖에 끝 셀을 지정하세요.");
  if (distance+count>4096) throw Error("원본과 끝 셀을 포함해 최대 4,096셀까지 가능합니다.");
  if (count>1 && !["values","formats","extend"].includes(mode))
    throw Error("이 옵션의 원본은 시작 셀 한 개만 지정하세요.");
  const length=distance-Number(mode==="interpolate");
  if (!length) throw Error("두 끝값 사이에 한 셀 이상이 필요합니다.");
  const items=mode==="custom"?String(list??"").split(/[,\n]/).map(x=>x.trim()):[];
  if (mode==="custom" && (items.length<2 || items.length>256 || items.some(x=>!x || x.length>200 || /[\x00-\x1f\ufffe\uffff]/.test(x)) || new Set(items).size!==items.length))
    throw Error("서로 다른 항목 2~256개를 쉼표나 줄바꿈으로 구분하세요. 항목당 최대 200자입니다.");
  if (mode==="growth" && (typeof rate!=="number" || !Number.isFinite(rate)))
    throw Error("증가율을 숫자로 입력하세요.");
  const point=i=>({row:(sign>0?top:bottom)+(vertical?sign*i:0),col:(sign>0?left:right)+(vertical?0:sign*i)});
  const pairs=Array.from({length},(_,i)=>({from:point(i%count),to:point(count+i)}));
  const target=rectangle(label(pairs[0].to)+":"+label(pairs.at(-1).to));
  const extent=rectangle(label(point(0))+":"+stop.a1);
  return {source,target,extent,pairs,items,sign,point,distance};
}

function numeric(c) {
  if (c.is || (c.attrs.t && c.attrs.t!=="n") || !c.v?.text?.trim()) return NaN;
  return Number(c.v.text);
}
function number(c) {
  const value=numeric(c);
  if (!Number.isFinite(value)) throw Error("원본과 보간 끝값에는 숫자나 날짜가 필요합니다.");
  return value;
}
function textValue(sheet,c) {
  const index=c.attrs.t==="s"?Number(c.v?.text):null;
  if (index===null && !c.is) return c.v?.text??"";
  let i=0,value="";
  const xml=c.is?sheet.xml:sheet.read("xl/sharedStrings.xml");
  walk(xml,(n,p)=>{
    if (n.name==="t" && p?.name!=="rPh" && (c.is?n.start>=c.is.start && n.end<=c.is.end:i===index)) value+=n.text??"";
    if (n.name==="si") i++;
  },new Set(["t"]));
  return value;
}

function sequence(sheet,cells,plan,{mode,rate},bytes) {
  const {items,point,sign,distance,source}=plan;
  const first=cells(point(0));
  if (mode==="extend") {
    const seeds=Array.from({length:source.count},(_,i)=>cells(point(i)));
    if (seeds.length<2 || seeds.some(c=>c.f || !Number.isFinite(numeric(c)))) return null;
    const a=number(first),step=number(seeds[1])-a;
    if (seeds.some((c,i)=>Math.abs(number(c)-(a+i*step))>1e-12*Math.max(1,Math.abs(number(c)))))
      throw Error("일정한 간격의 숫자를 선택하거나 값만 복사를 사용하세요.");
    return i=>a+step*(source.count+i);
  }
  if (mode==="interpolate") {
    const a=number(first),b=number(cells(point(distance)));
    return i=>a+(b-a)*((i+1)/distance);
  }
  if (mode==="growth") {
    let value=number(first);
    return ()=>value*=1+rate/100;
  }
  if (mode==="workdays") {
    const epoch=uses1904(bytes);
    const start=number(first),fraction=start-Math.floor(start);
    let serial=Math.floor(start);
    function check() {
      if (serial<(epoch?0:1) || serial>(epoch?2957003:2958465) || (!epoch && serial===60))
        throw Error("지원하는 날짜 범위를 확인하세요. 1900년 2월 29일은 제외합니다.");
    }
    check();
    return ()=>{
      let day;
      do {
        serial+=sign;
        if (!epoch && serial===60) serial+=sign;
        check();
        // 1904-01-01 was Friday. Excel's 1900 calendar inserts a fictitious leap day.
        day=mod(serial+(epoch?5:serial>60?-1:0),7);
      } while (day===0 || day===6);
      return serial+fraction;
    };
  }
  const seed=textValue(sheet,first);
  const groups=mode==="days"?days:mode==="months"?months:mode==="quarters"?quarters:[items];
  const candidates=mode==="days" || mode==="months"?[...groups,groups.at(-1).map(s=>s.slice(0,3))]:groups;
  const values=candidates.find(row=>row.includes(seed));
  if (!values) throw Error("시작 셀의 값이 선택한 목록에 없습니다.");
  const start=values.indexOf(seed);
  return i=>{
    const value=values[mod(start+sign*(i+1),values.length)];
    return mode==="quarters" && Number.isFinite(numeric(first))?Number(value):value;
  };
}

function literal(value,p) {
  if (typeof value==="string")
    return {type:"inlineStr",body:"<"+p+"is><"+p+"t>"+escapeText(value)+"</"+p+"t></"+p+"is>"};
  if (!Number.isFinite(value)) throw Error("채울 값이 숫자 범위를 벗어납니다.");
  return {body:"<"+p+"v>"+Number(value.toPrecision(15))+"</"+p+"v>"};
}

export async function autoFill(bytes,name,request) {
  const plan=fillPlan(request),{mode}=request;
  let sheet=openSheet(bytes,name);
  const check=scan(sheet.xml,{source:plan.extent,target:plan.target});
  const engine=await import("@betteroffice/xlsx");
  await engine.initWasm();
  if (mode!=="formats" && mode!=="extend" && (Array.from({length:plan.source.count},(_,i)=>plan.point(i)).some(p=>check(p).f) ||
      (mode==="interpolate" && check(plan.point(plan.distance)).f)))
    sheet=openSheet(recalculate(engine,bytes),name);
  const changes=new Map(),put=(path,xml)=>changes.set(path,strToU8(xml));
  let book;
  try {
    const xml=transferCells(sheet,{...plan,source:plan.extent},put,(cells,xml)=>{
      const next=["values","formats"].includes(mode)?null:sequence({...sheet,xml},cells,plan,request,bytes);
      let index=0;
      return ({xml,src,dest,from,to,p})=>{
        if (mode==="formats") {
          const body=dest.end===dest.tagEnd?"":xml.slice(dest.tagEnd,xml.lastIndexOf("</",dest.end-1));
          return {type:dest.attrs.t,body,s:src.style};
        }
        if (next) {
          const s=["extend","interpolate"].includes(mode)?dest.attrs.s:src.style;
          return {...literal(next(index++),p),s};
        }
        let formula;
        if (mode==="extend" && src.f) {
          book??=engine.openWorkbook(bytes);
          const [result]=engine.translateFormulasOn(book,[{formula:src.f.text,from,to}]);
          if (!result.ok) throw Error("수식 참조를 이동할 수 없습니다.");
          formula=result.formula;
        }
        return copyContent(xml,src,p,formula);
      };
    });
    put(sheet.path,xml);
    const result=saveChanges(sheet,changes);
    return mode==="formats"?result:recalculate(engine,result);
  } finally {book?.dispose();}
}
