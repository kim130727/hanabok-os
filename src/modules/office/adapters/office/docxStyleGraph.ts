export type StyleKind="paragraph"|"character"|"table"|"numbering";
export type StyleNode={
  id:string; name:string; type:StyleKind; base:string; link:string; num:string;
  locked:boolean; latent?:string; hidden:boolean; quick:boolean; priority:string; isDefault:boolean;
};
export type Numbering={id:string; abstract:string; link:string; source:string; levels:string[]};
export type StyleModel={styles:StyleNode[]; tables:string[]; lists:Numbering[]};
export const kinds:Record<StyleKind,string>={paragraph:"문단",character:"문자",table:"표",numbering:"목록"};
export const defaultId=(styles:StyleNode[],kind:StyleKind)=>
  styles.find(s=>s.type===kind && s.isDefault)?.id??"";

export function changeStyle(styles:StyleNode[],id:string,patch:Partial<StyleNode>) {
  const target=styles.find(s=>s.id===id)!;
  return styles.map(s=>{
    if (s.id===id) return {...s,...patch};
    if (patch.isDefault && s.type===target.type && s.isDefault) return {...s,isDefault:false};
    if (patch.link!==undefined) {
      if (patch.link===s.id) return {...s,link:id};
      if (s.link===id || (patch.link && s.link===patch.link)) return {...s,link:""};
    }
    return s;
  });
}

// A reciprocal paragraph/character link is valid. Only inheritance and
// numbering redirects participate in cycle detection.
export function validateStyles({styles,lists,tables}:StyleModel) {
  const ids=new Map(styles.map(s=>[s.id,s]));
  const labels=new Map<string,string>();
  const defaults=new Set<string>();
  const fold=(value:string)=>value.trim().normalize("NFC").toLowerCase();
  if (ids.size!==styles.length) return "스타일 ID가 중복되었습니다.";
  for(const s of styles) {
    if (!s.id || !s.name.trim() || /[\u0000-\u001f]/.test(s.name)) return "스타일 ID와 이름을 확인하세요.";
    for (const label of [s.id,s.name]) {
      const key=fold(label);
      if (labels.has(key) && labels.get(key)!==s.id) return "스타일 ID 또는 이름 충돌 · "+label;
      labels.set(key,s.id);
    }
    if (s.isDefault && defaults.has(s.type)) return "같은 종류의 기본 스타일이 중복되었습니다.";
    if (s.isDefault) defaults.add(s.type);
    if (s.priority!=="" && !/^\d{1,9}$/.test(s.priority)) return "빠른 스타일 순서는 0 이상의 정수로 입력하세요.";
    if (s.base && !(s.type==="character" && s.base==="DefaultParagraphFont" && !ids.has(s.base)) &&
        ids.get(s.base)?.type!==s.type) return "기준 스타일을 확인하세요 · "+s.id;
    if (s.link) {
      const other=ids.get(s.link);
      if (!other || !(s.type==="paragraph" && other.type==="character" ||
        s.type==="character" && other.type==="paragraph")) return "문단·문자 연결 대상을 확인하세요 · "+s.id;
    }
  }
  if (tables.some(id=>id && ids.get(id)?.type!=="table")) return "표 스타일 대상을 확인하세요.";
  const numbers=new Set(lists.map(n=>n.id));
  for(const s of styles) if (s.num && s.num!=="0" && !numbers.has(s.num)) return "목록 번호를 확인하세요 · "+s.id;
  const next=new Map<string,string>();
  for (const s of styles) {
    if (s.base) next.set(s.id,s.base);
  }
  // Keep user-supplied style IDs separate from numbering keys.
  const redirect=new Map<string,string>();
  for (const s of styles) if (s.type==="numbering" && s.num && s.num!=="0") redirect.set("s:"+s.id,"n:"+s.num);
  for (const list of lists) {
    if (list.source) redirect.set("n:"+list.id,"s:"+list.source);
    if ([list.source,list.link].some(id=>id && ids.get(id)?.type!=="numbering"))
      return "목록 스타일 대상을 확인하세요 · "+list.id;
  }
  for(const edges of [next,redirect]) {
    const done=new Set<string>();
    for(const start of edges.keys()) {
      const path=new Set<string>();
      let key:string|undefined=start;
      while(key && !done.has(key)) {
        if (path.has(key)) return "순환 참조 · "+key;
        path.add(key);
        key=edges.get(key);
      }
      for(const id of path) done.add(id);
    }
  }
  return "";
}

export type StyleUsage={refs:string[];numbers:string[];implicit:StyleKind[]};
export function usedStyles({styles,tables,lists}:StyleModel,usage:StyleUsage) {
  const ids=new Map(styles.map(s=>[s.id,s]));
  const nums=new Map(lists.map(n=>[n.id,n]));
  const pending=[...usage.refs,...usage.implicit.map(k=>defaultId(styles,k))];
  const tableDefault=defaultId(styles,"table");
  for (const table of tables) pending.push(table||tableDefault);
  const seen=new Set<string>();
  const visitedLists=new Set<string>();
  function addList(num:string) {
    if (visitedLists.has(num)) return;
    visitedLists.add(num);
    const list=nums.get(num);
    if (list) { pending.push(list.link,list.source); for (const level of list.levels) pending.push(level); }
  }
  for(const num of usage.numbers) addList(num);
  while(pending.length) {
    const id=pending.pop()!;
    const s=ids.get(id);
    if (!s || seen.has(id)) continue;
    seen.add(id);
    pending.push(s.base,s.link);
    if (s.num) addList(s.num);
  }
  return seen;
}

export function quickStyles(styles:StyleNode[]) {
  return styles.filter(s=>s.quick && !s.hidden)
    .sort((a,b)=>Number(a.priority||99)-Number(b.priority||99));
}

// Follow only basedOn. A link is a paired style, not a parent.
export function inheritance(styles:StyleNode[],start:string) {
  const byId=new Map(styles.map(s=>[s.id,s]));
  const ids:string[]=[];
  const seen=new Set<string>();
  let id=start;
  while (id && !seen.has(id)) {
    seen.add(id);
    ids.push(id);
    id=byId.get(id)?.base??"";
  }
  return ids;
}

export function effectiveColor(styles:StyleNode[],colors:Map<string,string>,
  run:{paragraph:string;character:string;direct:string}) {
  if (run.direct) return {value:run.direct,origin:"직접 지정"};
  for (const kind of ["character","paragraph"] as const) {
    const start=styles.some(s=>s.type===kind && s.id===run[kind])?run[kind]:defaultId(styles,kind);
    for (const id of inheritance(styles,start)) {
      const color=colors.get(id);
      if (color) return {value:color,origin:id};
    }
  }
}
