export const emptySpacing={
  contextual:"",before:"",after:"",grid:"",rule:"",height:"",except:false,
  left:"",right:"",align:"",
};
export type SpacingDraft=typeof emptySpacing;
export const lineRules=[
  {id:"exact",label:"고정",command:"docx.344"},
  {id:"atLeast",label:"최소",command:"docx.345"},
  {id:"auto",label:"배수",command:"docx.346"},
];
export const alignLabels:Record<string,string>={left:"왼쪽",center:"가운데",right:"오른쪽",both:"양쪽"};

function units(text:string,scale:number,min:number,max:number,label:string) {
  const n=Number(text);
  const raw=n*scale;
  if (!text.trim() || !Number.isFinite(n) || n<min || n>max || Math.abs(Math.round(raw)-raw)>1e-7)
    throw Error(label+" 범위와 단위를 확인하세요.");
  return String(Math.round(raw));
}

export function encodeSpacing(draft:SpacingDraft) {
  for (const flag of [draft.contextual,draft.before,draft.after,draft.grid])
    if (!["","1","0","inherit"].includes(flag)) throw Error("간격 설정을 확인하세요.");
  if (draft.align && draft.align!=="inherit" && !Object.hasOwn(alignLabels,draft.align))
    throw Error("문단 정렬을 확인하세요.");
  const {rule}=draft;
  let line="";
  if (rule && rule!=="inherit") {
    if (!lineRules.some(r=>r.id===rule)) throw Error("줄 높이 방식을 확인하세요.");
    line=rule==="auto"?units(draft.height,240,0.5,10,"줄 간격 배수"):units(draft.height,20,0.05,1584,"줄 높이");
  }
  const indent=(text:string)=>text===""?"":units(text,20,-1584,1584,"들여쓰기");
  return {...draft,line,left:indent(draft.left),right:indent(draft.right)};
}

export function changesLine(rule:string,except:boolean,direct:boolean) {
  return !!rule && !(except && direct);
}

export function spacingTargets<T extends {block:number;direct:boolean}>(
  paragraphs:T[],from:number,to:number,draft:SpacingDraft,
) {
  if (!Number.isInteger(from) || !Number.isInteger(to) || from<0 || from>to || to>=paragraphs.length ||
      paragraphs[from].block!==paragraphs[to].block)
    throw Error("연속된 본문 문단을 선택하세요.");
  const other=draft.contextual || draft.before || draft.after || draft.grid || draft.left || draft.right || draft.align;
  return paragraphs.slice(from,to+1).filter(p=>other || changesLine(draft.rule,draft.except,p.direct));
}
