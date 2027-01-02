import {rectangle,position} from "./xlsxRangeEdit.js";
import {contains,escapeText} from "./xlsxPasteParts.js";
import {sortPalette} from "./xlsxCellStyle.js";
import {iconKeys} from "./xlsxSortKeys.js";

import {dateModes,dateCondition,groupKey} from "./xlsxDateFilter.js";

export const filterModes=[
  ["blank","빈 셀"],["nonblank","비어 있지 않은 셀"],["and","두 조건 모두 (AND)"],["or","두 조건 중 하나 (OR)"],
  ["top","상위 N개"],["bottom","하위 N개"],["percent","상위 백분율"],["average","평균 초과"],
  ["color","셀 색"],["icon","아이콘"],...dateModes,["dateGroup","날짜 그룹 트리"],
  ["reapply","필터 재적용"],["clearColumn","이 열 필터 해제"],["copy","필터된 영역 복사"]
];
export const comparisons=[
  ["equal","같음"],["notEqual","같지 않음"],["greaterThan","초과"],
  ["greaterThanOrEqual","이상"],["lessThan","미만"],["lessThanOrEqual","이하"]
];
function criterion(test) {
  if (!test || !comparisons.some(([op])=>op===test.op)) throw Error("비교 방법을 선택하세요.");
  const raw=test.value.trim();
  if (!raw || raw.length>255 || /[\x00-\x1f\ufffe\uffff]/.test(raw))
    throw Error("두 조건의 비교값을 각각 1~255자로 입력하세요.");
  const numeric=/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(raw);
  if (numeric && !Number.isFinite(Number(raw))) throw Error("비교할 숫자의 범위를 확인하세요.");
  const expected=numeric?Number(raw):raw.toUpperCase();
  const encoded=escapeText(raw.replace(/[~*?]/g,"~$&")).replaceAll('"',"&quot;");
  return {op:test.op,encoded,match:({value,error})=>{
    if (error || value==="") return false;
    if (numeric?typeof value!=="number":typeof value!=="string") return test.op==="notEqual";
    const actual=numeric?value:value.toUpperCase();
    const diff=numeric?actual-expected:actual.localeCompare(expected,"ko");
    switch(test.op) {
      case "equal":return diff===0;
      case "notEqual":return diff!==0;
      case "greaterThan":return diff>0;
      case "greaterThanOrEqual":return diff>=0;
      case "lessThan":return diff<0;
      case "lessThanOrEqual":return diff<=0;
    }
  }};
}

export function filterPlan({range,key,mode,first,second,amount,sample},restoring=false) {
  if (mode!=="clear" && !filterModes.some(([k])=>k===mode)) throw Error("필터 방식을 선택하세요.");
  const area=rectangle(range);
  if (area.count>4096) throw Error("머리글을 포함해 4,096셀 이내로 선택하세요.");
  if (area.rows<2) throw Error("머리글과 데이터 행을 함께 선택하세요.");
  const label=["clear","reapply","copy"].includes(mode)?area.a1.match(/^[A-Z]+/)[0]:key.trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(label)) throw Error("기준 열 이름을 입력하세요.");
  const {col}=position(label+"1");
  if (col<area.left || col>area.right) throw Error("기준 열이 필터 범위 밖에 있습니다.");
  const keyRange=label+(area.top+2)+":"+label+(area.bottom+1);
  const tests=mode==="and" || mode==="or"?[criterion(first),criterion(second)]:[];
  if (["top","bottom","percent"].includes(mode)) {
    const limit=mode==="percent"?100:500;
    if (!Number.isInteger(amount) || amount<1 || amount>limit) throw Error("1~"+limit+" 사이의 정수를 입력하세요.");
  }
  let index;
  if (!restoring && (mode==="color" || mode==="icon")) {
    const point=position((sample??"").trim().toUpperCase());
    if (!contains(rectangle(keyRange),point)) throw Error("기준 셀은 "+keyRange+" 안에서 선택하세요.");
    index=point.row-area.top-1;
  }
  return {area,keyRange,col,tests,index};
}

// Build the native filter and the row predicate from the same thresholds.
export function condition(sheet,plan,request,entries,rules,put,p,epoch,saved) {
  const {mode,amount}=request;
  const {tests,index}=plan;
  if (mode==="dateGroup" || dateModes.some(([id])=>id===mode)) return dateCondition(request,epoch,p);
  if (mode==="blank") return {xml:'<'+p+'filters blank="1"/>',match:e=>e.value===""};
  if (mode==="nonblank") return {
    xml:'<'+p+'customFilters><'+p+'customFilter operator="notEqual" val=" "/></'+p+'customFilters>',
    match:e=>e.value!==""
  };
  if (tests.length) {
    const both=mode==="and";
    const body=tests.map(t=>'<'+p+'customFilter operator="'+t.op+'" val="'+t.encoded+'"/>').join("");
    return {xml:'<'+p+'customFilters and="'+Number(both)+'">'+body+'</'+p+'customFilters>',
      match:e=>both?tests.every(t=>t.match(e)):tests.some(t=>t.match(e))};
  }
  if (mode==="color") {
    const palette=sortPalette(sheet,"colorFilter",put);
    const color=saved?palette.lookup(saved.dxfId):palette.color(entries[index].style);
    if (!color) throw Error("단색 채우기가 지정된 기준 셀을 선택하세요.");
    return {xml:'<'+p+'colorFilter cellColor="1" dxfId="'+(saved?Number(saved.dxfId):palette.record(color))+'"/>',
      match:e=>palette.color(e.style)===color};
  }
  if (mode==="icon") {
    const set=iconKeys(rules,plan,entries),id=saved?Number(saved.iconId):entries[index].marker;
    if (saved && (set!==saved.iconSet || !Number.isInteger(id))) throw Error("아이콘 집합이 변경되었습니다.");
    if (id===undefined) throw Error("기준 셀에 아이콘이 없습니다.");
    return {xml:'<'+p+'iconFilter iconSet="'+set+'" iconId="'+id+'"/>',match:e=>e.marker===id};
  }
  const numbers=entries.map(e=>e.value).filter(Number.isFinite);
  if (!numbers.length) throw Error("기준 열에 숫자가 없습니다.");
  if (mode==="average") {
    const mean=numbers.reduce((sum,v)=>sum+v,0)/numbers.length;
    if (!Number.isFinite(mean)) throw Error("평균을 계산할 수 없습니다.");
    return {xml:'<'+p+'dynamicFilter type="aboveAverage" val="'+mean+'"/>',
      match:e=>Number.isFinite(e.value) && e.value>mean};
  }
  const top=mode!=="bottom",percent=mode==="percent";
  const count=percent?Math.max(1,Math.floor(numbers.length*amount/100)):Math.min(amount,numbers.length);
  numbers.sort((a,b)=>top?b-a:a-b);
  const cutoff=numbers[count-1];
  return {xml:'<'+p+'top10 top="'+Number(top)+'" percent="'+Number(percent)+'" val="'+amount+'" filterVal="'+cutoff+'"/>',
    match:e=>Number.isFinite(e.value) && (top?e.value>=cutoff:e.value<=cutoff)};
}

// Read native conditions so an edited workbook can be filtered again without
// retaining the original sample cell, thresholds or a parallel request log.
export function restoredRequest(node) {
  const {name,attrs:a,items=[]}=node;
  if (name==="filters") {
    if (a.blank==="1" && !items.length) return {mode:"blank"};
    if (items.length && items.every(n=>n.name==="dateGroupItem"))
      return {mode:"dateGroup",groups:items.map(n=>groupKey(n.attrs))};
  }
  if (name==="customFilters" && items.every(n=>n.name==="customFilter")) {
    if (items.length===1 && items[0].attrs.operator==="notEqual" && items[0].attrs.val===" ") return {mode:"nonblank"};
    if (items.length===2) {
      const [first,second]=items.map(({attrs})=>({op:attrs.operator,value:attrs.val.replace(/~([~*?])/g,"$1")}));
      return {mode:a.and==="1"?"and":"or",first,second};
    }
  }
  if (name==="top10") return {mode:a.percent==="1"?"percent":a.top==="0"?"bottom":"top",amount:Number(a.val)};
  if (name==="dynamicFilter") {
    if (a.type==="aboveAverage") return {mode:"average"};
    if (dateModes.some(([id])=>id===a.type)) return {mode:a.type};
  }
  if (name==="colorFilter" && /^\d+$/.test(a.dxfId)) return {mode:"color"};
  if (name==="iconFilter") return {mode:"icon"};
  throw Error("지원하지 않는 필터 조건을 보호하기 위해 재적용을 중단했습니다.");
}
