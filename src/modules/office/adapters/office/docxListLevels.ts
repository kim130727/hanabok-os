export type ListLevel={
  id:string; depth:number; sample:string; count:number; start:string; restart:string;
  format:string; pattern:string; align:string; tab:string; picture:boolean; legal:boolean;
};

export type ListEdit={
  mode?:"decimal"|"legal"|"symbol"|"picture";
  start?:string; restart?:string; prefix?:string; suffix?:string;
  symbol?:string; picture?:Uint8Array; align?:string; tab?:string;
};

export const levelKey=(level:Pick<ListLevel,"id"|"depth">)=>level.id+":"+level.depth;

export function numberPattern(level:ListLevel,edit:ListEdit) {
  const {depth,pattern}=level;
  const match=pattern.match(/%[1-9](?:.*%[1-9])?/);
  const preserve=!edit.mode && match && level.format!=="bullet";
  const core=edit.mode==="legal"?Array.from({length:depth+1},(_,i)=>"%"+(i+1)).join("."):
    preserve?match[0]:"%"+(depth+1);
  const prefix=preserve?pattern.slice(0,match.index):"";
  const suffix=preserve?pattern.slice(match.index!+core.length):".";
  return {prefix,suffix,pattern:(edit.prefix??prefix)+core+(edit.suffix??suffix)};
}

export function previewLevel(level:ListLevel,edit:ListEdit,starts:string[]) {
  if (edit.mode==="symbol") return edit.symbol??"◆";
  if (edit.mode==="picture") return "●";
  const pattern=edit.mode || edit.prefix!==undefined || edit.suffix!==undefined?
    numberPattern(level,edit).pattern:level.pattern;
  return pattern.replace(/%([1-9])/g,(_,n)=>starts[Number(n)-1]??"1");
}

const invalidXml=/[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u;
export function validateLevel(level:ListLevel,edit:ListEdit) {
  if (edit.start!==undefined && !/^(0|[1-9]\d{0,8})$/.test(edit.start))
    return "시작 번호는 0~999999999 사이의 정수로 입력하세요.";
  if (edit.restart!==undefined && (!/^\d$/.test(edit.restart) || !level.depth || Number(edit.restart)>level.depth))
    return "현재 수준보다 높은 수준만 재시작 기준으로 지정할 수 있습니다.";
  for (const part of [edit.prefix,edit.suffix]) if (part && (part.length>32 || invalidXml.test(part) || part.includes("%")))
    return "접두사와 접미사는 % 없이 각각 32자까지 입력하세요.";
  if (edit.mode==="symbol" && (!edit.symbol?.trim() || [...edit.symbol].length>8 || invalidXml.test(edit.symbol) || edit.symbol.includes("%")))
    return "글머리 기호는 % 없이 1~8자로 입력하세요.";
  if (edit.mode==="picture" && !edit.picture) return "그림 글머리에 사용할 PNG를 선택하세요.";
  if (edit.align!==undefined && !["left","center","right"].includes(edit.align)) return "번호 정렬을 선택하세요.";
  if (edit.tab!==undefined && (!edit.tab.trim() || !Number.isInteger(Number(edit.tab)*20) ||
      Number(edit.tab)<0 || Number(edit.tab)>1584)) return "탭 위치는 0~1584pt 범위에서 0.05pt 단위로 입력하세요.";
  return "";
}

export const maxPictureBytes=512*1024;
export function checkPng(bytes:Uint8Array) {
  const signature=[137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82];
  if (bytes.length<33 || bytes.length>maxPictureBytes || signature.some((v,i)=>v!==bytes[i]))
    throw Error("512KB 이하의 PNG 그림을 선택하세요.");
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.length);
  for (const size of [view.getUint32(16),view.getUint32(20)])
    if (!size || size>1024) throw Error("가로와 세로가 각각 1024px 이하인 그림을 선택하세요.");
}
