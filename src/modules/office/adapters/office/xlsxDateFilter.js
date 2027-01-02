import {calendarText} from "./xlsxDates.js";

export const dateModes=[
  ["today","오늘"],["yesterday","어제"],["thisWeek","이번 주"],
  ["lastMonth","지난 달"],["thisQuarter","이번 분기"],["thisYear","올해"]
];

export function dayKey(value,epoch) {
  return Number.isFinite(value)?calendarText(Math.floor(value),epoch):null;
}

// Use local calendar fields, then UTC for day arithmetic across DST changes.
function bounds(mode,now,epoch) {
  const year=now.getFullYear(),month=now.getMonth(),day=now.getDate();
  const serial=(m,d)=>{
    const utc=Date.UTC(year,m,d);
    if (!Number.isFinite(utc)) throw Error("필터 기준일을 확인하세요.");
    const start=epoch?Date.UTC(1904,0,1):Date.UTC(1899,11,utc<Date.UTC(1900,2,1)?31:30);
    return (utc-start)/86400000;
  };
  const today=serial(month,day),sunday=day-now.getDay(),quarter=month-month%3;
  switch(mode) {
    case "today":return [today,today+1];
    case "yesterday":return [today-1,today];
    case "thisWeek":return [serial(month,sunday),serial(month,sunday+7)];
    case "lastMonth":return [serial(month-1,1),serial(month,1)];
    case "thisQuarter":return [serial(quarter,1),serial(quarter+3,1)];
    case "thisYear":return [serial(0,1),serial(12,1)];
    default:throw Error("지원하지 않는 날짜 조건입니다.");
  }
}

function groupItem(key,p,epoch) {
  const [year,month,day]=key.split("-").map(Number);
  const level=day?"day":month?"month":"year";
  const date=new Date(Date.UTC(year,(month??1)-1,day??1));
  if (!/^\d{4}(-\d\d(-\d\d)?)?$/.test(key) || year<(epoch?1904:1900) ||
      (key!=="1900-02-29" && !date.toISOString().startsWith(key)))
    throw Error("날짜 그룹을 확인하세요.");
  return '<'+p+'dateGroupItem year="'+year+'"'+(month?' month="'+month+'"':"")+
    (day?' day="'+day+'"':"")+' dateTimeGrouping="'+level+'"/>';
}

export function dateCondition({mode,groups,asOf=new Date()},epoch,p) {
  if (mode!=="dateGroup") {
    const [min,max]=bounds(mode,asOf,epoch);
    return {xml:'<'+p+'dynamicFilter type="'+mode+'" val="'+min+'" maxVal="'+max+'"/>',
      match:e=>Number.isFinite(e.value) && e.value>=min && e.value<max};
  }
  if (!Array.isArray(groups) || !groups.length || groups.length>4096)
    throw Error("날짜 그룹을 한 개 이상 선택하세요.");
  const selected=new Set(groups);
  const xml=[...selected].sort().map(key=>groupItem(key,p,epoch)).join("");
  return {xml:"<"+p+"filters>"+xml+"</"+p+"filters>",match:e=>{
    const key=dayKey(e.value,epoch);
    return key!==null && (selected.has(key) || selected.has(key.slice(0,7)) || selected.has(key.slice(0,4)));
  }};
}

export function groupKey({year,month,day,dateTimeGrouping}) {
  const size=["year","month","day"].indexOf(dateTimeGrouping)+1;
  if (!size) throw Error("지원하지 않는 날짜 그룹입니다.");
  return [year,month,day].slice(0,size).map(s=>String(s).padStart(2,"0")).join("-");
}
