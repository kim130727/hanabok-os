import type {StyleNode} from "./docxStyleGraph";

export const defaultUnits={
  size:{label:"글자 크기",factor:2,min:1,max:400},
  before:{label:"문단 앞 간격",factor:20,min:0,max:1584},
  after:{label:"문단 뒤 간격",factor:20,min:0,max:1584},
  line:{label:"줄 높이",factor:240,min:0.5,max:10},
};
export type Metric=keyof typeof defaultUnits;
export const metricKeys=Object.keys(defaultUnits) as Metric[];
export const emptyDefaults={size:"",font:"",before:"",after:"",line:"",fallback:false,restrict:false};
export type DefaultDraft=typeof emptyDefaults;

export function encodeDefaults(draft:DefaultDraft) {
  const font=draft.font.trim();
  if (draft.font && (!font || font.length>65 || /[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(font)))
    throw Error("글꼴 이름은 1~65자로 입력하세요.");
  const values={font,size:"",before:"",after:"",line:""};
  for (const key of metricKeys) {
    if (draft[key]==="") continue;
    const {label,factor,min,max}=defaultUnits[key];
    const value=Number(draft[key]);
    const raw=value*factor;
    if (!draft[key].trim() || !Number.isFinite(value) || value<min || value>max ||
        Math.abs(raw-Math.round(raw))>1e-8) throw Error(label+" 범위와 단위를 확인하세요.");
    values[key]=String(Math.round(raw));
  }
  return values;
}

export function moveGallery(styles:StyleNode[],ordered:StyleNode[],index:number,step:number) {
  const to=index+step;
  if (index<0 || index>=ordered.length || to<0 || to>=ordered.length) return styles;
  const ids=ordered.map(s=>s.id);
  [ids[index],ids[to]]=[ids[to],ids[index]];
  const priority=new Map(ids.map((id,i)=>[id,String(i+1)]));
  return styles.map(s=>priority.has(s.id)?{...s,priority:priority.get(s.id)!}:s);
}

export type Latent={name:string;locked:boolean;priority:string};
export function activateStyle(styles:StyleNode[],entry:Latent,type:"paragraph"|"character"):StyleNode {
  const name=entry.name.trim();
  const reserved=new Set(styles.flatMap(s=>[s.id,s.name]).map(v=>v.trim().toLowerCase()));
  if (!name || reserved.has(name.toLowerCase())) throw Error("이미 사용 중인 스타일 이름입니다.");
  const stem=name.replace(/[^\p{L}\p{N}_]/gu,"").slice(0,80)||"Style";
  let id=stem;
  for (let i=1;reserved.has(id.toLowerCase());i++) id=stem+i;
  const base=styles.find(s=>s.type===type && s.isDefault)?.id??"";
  return {name,id,type,base,link:"",num:"",isDefault:false,hidden:false,quick:true,
    locked:entry.locked,priority:entry.priority,latent:entry.name};
}
