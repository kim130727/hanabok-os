import {walk} from "./xlsxRangeParts.js";
import {position,rectangle} from "./xlsxRangeEdit.js";
import {address,contains,intersects} from "./xlsxPasteParts.js";

export function sortPlan(request) {
  const {range,key,horizontal,header,by,sample}=request;
  if (!["value","custom","cellColor","fontColor","icon"].includes(by)) throw Error("정렬 기준을 선택하세요.");
  const area=rectangle(range);
  if (area.count>4096) throw Error("머리글을 포함해 최대 4,096셀까지 정렬할 수 있습니다.");
  const index=key.trim().toUpperCase();
  if (!(horizontal?/^[1-9]\d{0,6}$/:/^[A-Z]{1,3}$/).test(index))
    throw Error(horizontal?"행 번호를 입력하세요.":"열 이름을 입력하세요.");
  const axis=horizontal?Number(index)-1:position(index+"1").col;
  const start=(horizontal?area.left:area.top)+(header?1:0),end=horizontal?area.right:area.bottom;
  const lo=horizontal?area.top:area.left,hi=horizontal?area.bottom:area.right;
  if (axis<lo || axis>hi) throw Error("정렬 기준이 선택 범위 밖에 있습니다.");
  if (end<=start) throw Error("머리글을 제외하고 두 개 이상의 항목을 선택하세요.");
  const point=(i,j=axis)=>horizontal?{row:j,col:i}:{row:i,col:j};
  const ref=(i,j)=>horizontal?address(j,i):address(i,j);
  const keyRange=ref(start,axis)+":"+ref(end,axis);
  const data=ref(start,lo)+":"+ref(end,hi);
  const list=by==="custom"?(request.list??"").split(/[,\n]/).map(v=>v.trim()):[];
  const normalize=s=>request.caseSensitive?s:s.toUpperCase();
  if (by==="custom" && (list.length<2 || list.join(",").length>255 || list.some(x=>!x || /[\x00-\x1f\ufffe\uffff]/.test(x)) ||
      new Set(list.map(normalize)).size!==list.length))
    throw Error("서로 다른 목록 항목을 쉼표나 줄바꿈으로 구분해 255자 이내로 입력하세요.");
  let example;
  if (["cellColor","fontColor","icon"].includes(by)) {
    example=position((sample??"").toUpperCase().trim());
    if (!contains(rectangle(keyRange),example)) throw Error("기준 셀은 "+keyRange+" 안에서 선택하세요.");
  }
  return {area,keyRange,data,example,point,start,end,lo,hi,count:end-start+1,list,normalize};
}

export function columnContext(sheet,visit=()=>{}) {
  const rules=[],inline=new Map();
  let cell="";
  walk(sheet.xml,(n,p)=>{
    visit(n,p);
    if (n.name==="t" && p?.name!=="rPh") cell+=n.text??"";
    if (n.name==="c") {
      if (n.attrs.t==="inlineStr") inline.set(n.attrs.r,cell);
      cell="";
    }
    if (n.name==="cfvo" && p?.name==="iconSet") (p.steps??=[]).push(n.attrs);
    if (n.name==="iconSet" && p?.name==="cfRule") p.icons=n;
    if (n.name==="cfRule" && n.icons && p?.attrs.sqref)
      rules.push({icons:n.icons,ref:p.attrs.sqref});
  },new Set(["t"]));
  const strings=[];
  if (sheet.zip.entries.has("xl/sharedStrings.xml")) {
    let text="";
    walk(sheet.read("xl/sharedStrings.xml"),(n,p)=>{
      if (n.name==="t" && p?.name!=="rPh") text+=n.text??"";
      if (n.name==="si") {strings.push(text);text="";}
    },new Set(["t"]));
  }
  function read(c) {
    const v=c.v?.text;
    if (c.attrs.t==="e") return {error:true};
    if (c.attrs.t==="b") return {value:v==="1"};
    if (c.attrs.t==="s") {
      if (strings[Number(v)]===undefined) throw Error("공유 문자열을 확인하세요.");
      return {value:strings[Number(v)]};
    }
    if (c.attrs.t==="inlineStr") return {value:inline.get(c.attrs.r)??""};
    if (v===undefined || v==="") return {value:""};
    return {value:c.attrs.t && c.attrs.t!=="n"?v:Number(v)};
  }
  return {rules,read};
}

const flag=s=>s==="1" || s==="true";
export function sortContext(sheet,plan,horizontal) {
  const {area,start,end}=plan;
  const hidden=new Set();
  let filter;
  const {rules,read}=columnContext(sheet,(n,p)=>{
    if (flag(n.attrs.hidden)) {
      if (!horizontal && n.name==="row") hidden.add(Number(n.attrs.r)-1);
      if (horizontal && n.name==="col")
        for(let i=Math.max(start,Number(n.attrs.min)-1);i<=Math.min(end,Number(n.attrs.max)-1);i++) hidden.add(i);
    }
    if (n.name==="autoFilter" && p?.name==="worksheet" && n.attrs.ref) filter=rectangle(n.attrs.ref);
    if (n.name==="hyperlink" && n.attrs.ref && intersects(area,rectangle(n.attrs.ref)))
      throw Error("하이퍼링크가 있는 범위는 정렬할 수 없습니다.");
  });
  if (filter && intersects(filter,area) && (horizontal || filter.a1!==area.a1 || area.a1===plan.data))
    throw Error("자동 필터가 설정된 범위는 머리글을 포함한 전체 범위를 위에서 아래로 정렬하세요.");
  const indices=[];
  for(let i=start;i<=end;i++) if (!hidden.has(i)) indices.push(i);
  if (indices.length<2) throw Error("표시된 정렬 항목이 두 개 이상 필요합니다.");
  return {indices,rules,read,inFilter:filter?.a1===area.a1};
}

// Resolve the displayed icon index from the rule, including hidden values.
export function iconKeys(rules,plan,entries) {
  const range=rectangle(plan.keyRange);
  const matches=rules.filter(r=>r.ref.trim().split(/\s+/).some(ref=>intersects(rectangle(ref),range)));
  if (matches.length!==1 || rectangle(matches[0].ref).a1!==range.a1)
    throw Error("정렬 기준 전체에 같은 아이콘 집합 규칙 하나가 필요합니다.");
  const {attrs,steps=[]}=matches[0].icons;
  const iconSet=attrs.iconSet??"3TrafficLights1";
  if (!/^[345][A-Za-z0-9]+$/.test(iconSet) || steps.length!==Number(iconSet[0]))
    throw Error("지원하지 않는 아이콘 집합입니다.");
  const values=entries.map(x=>x.value).filter(Number.isFinite).sort((a,b)=>a-b);
  if (!values.length) throw Error("아이콘을 계산할 숫자가 없습니다.");
  const cuts=steps.slice(1).map(({type,val,gte})=>{
    let threshold=Number(val);
    if (type==="percent") threshold=values[0]+(values.at(-1)-values[0])*threshold/100;
    else if (type==="percentile") {
      const pos=(values.length-1)*threshold/100,i=Math.floor(pos);
      threshold=values[i]+(values[Math.ceil(pos)]-values[i])*(pos-i);
    } else if (type!=="num") throw Error("수식 기반 아이콘 규칙은 지원하지 않습니다.");
    if (!Number.isFinite(threshold)) throw Error("아이콘 경곗값을 확인하세요.");
    return {threshold,inclusive:gte===undefined || flag(gte)};
  });
  for (const e of entries) {
    if (!Number.isFinite(e.value)) continue;
    const rank=cuts.filter(c=>c.inclusive?e.value>=c.threshold:e.value>c.threshold).length;
    e.marker=flag(attrs.reverse)?cuts.length-rank:rank;
  }
  return iconSet;
}

export function comparator(request,plan,marker) {
  const {caseSensitive,numericText,descending,blanksFirst,errorsFirst,by}=request;
  const collator=new Intl.Collator("ko",{sensitivity:caseSensitive?"variant":"accent",caseFirst:"upper"});
  const ranks=new Map(plan.list.map((x,i)=>[plan.normalize(x),i]));
  const direction=descending?-1:1;
  function key(e) {
    if (e.error) return [errorsFirst?-1:1,0];
    if (e.value==="") return [blanksFirst?-2:2,0];
    if (by==="custom") {
      const rank=ranks.get(plan.normalize(String(e.value)));
      return [0,rank===undefined?1:0,rank??0];
    }
    let v=e.value;
    if (numericText && typeof v==="string" && /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(v.trim()) && Number.isFinite(Number(v)))
      v=Number(v);
    return [0,typeof v==="number"?0:typeof v==="string"?1:2,v];
  }
  return (a,b)=>{
    if (marker!==undefined) return (Number(b.marker===marker)-Number(a.marker===marker))*direction;
    const [ga,ta,va]=key(a),[gb,tb,vb]=key(b);
    if (ga!==gb || ga) return ga-gb;
    if (ta!==tb) return (ta-tb)*(by==="custom"?1:direction);
    return direction*(typeof va==="string"?collator.compare(va,vb):Number(va)-Number(vb));
  };
}
