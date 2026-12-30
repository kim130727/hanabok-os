export type Kind="header"|"footer";
export type Variant="default"|"even"|"first";
export type Scope=Variant|"odd";
export const actions={
  image:"이미지 삽입",field:"필드 삽입",table:"표 삽입",tabs:"탭 배치",text:"문구 추가",
  link:"웹 링크 추가·변경",previous:"이전 구역 연결",hide:"첫 쪽 번호 숨기기",remove:"구역 머리글 제거"
};
export const fields={PAGE:"현재 쪽",NUMPAGES:"전체 쪽 수",SECTIONPAGES:"구역 쪽 수",TITLE:"문서 제목",DATE:"날짜"};
export type Picture={bytes:Uint8Array;format:"png"|"jpeg";width:number;height:number};
export type StoryDraft={
  action:keyof typeof actions;kind:Kind;scope:Scope;index:number;align:string;
  cells:string[];field:string;address:string;link:number;width:string;picture?:Picture;inherit:boolean;
};
export const initial:StoryDraft={action:"image",kind:"header",scope:"default",index:0,align:"center",
  cells:["","",""],field:"PAGE",address:"",link:-1,width:"96",inherit:false};

export function variant(scope:Scope):Variant {
  return scope==="odd"?"default":scope;
}

export function available(kind:Kind,action:StoryDraft["action"]) {
  if (action==="previous"||action==="link"||action==="hide") return true;
  return kind==="header"?["image","field","remove"].includes(action):["table","tabs","text"].includes(action);
}

export function validateStory(d:StoryDraft,bodyWidth:number) {
  if (!Object.hasOwn(actions,d.action)||!available(d.kind,d.action)) throw Error("작업 종류를 확인하세요.");
  if (!["left","center","right"].includes(d.align)) throw Error("정렬을 확인하세요.");
  if (d.cells.length!==3||d.cells.some(t=>t.length>300||/[\u0000-\u001f\ufffe\uffff]/u.test(t)))
    throw Error("각 문구는 제어 문자 없이 300자 이내로 입력하세요.");
  if (d.action==="image") {
    const width=Number(d.width);
    if (!d.picture) throw Error("PNG 또는 JPEG 이미지를 선택하세요.");
    if (!Number.isFinite(width)||width<1||width*20>bodyWidth||width*d.picture.height/d.picture.width>1584)
      throw Error("이미지 너비와 높이가 용지에 맞도록 조정하세요.");
  }
  if (d.action==="field"&&!Object.hasOwn(fields,d.field)) throw Error("머리글 필드를 확인하세요.");
  if (["table","tabs"].includes(d.action)&&!d.cells.some(t=>t.trim())) throw Error("한 칸 이상 입력하세요.");
  if ((d.action==="text"||d.action==="link"&&d.link<0)&&!d.cells[0].trim()) throw Error("표시할 문구를 입력하세요.");
  if (d.action==="previous"&&d.index===0) throw Error("두 번째 구역부터 연결할 수 있습니다.");
}

// Complex fields can span multiple runs. Remove a complete PAGE field only,
// never a numeric literal or NUMPAGES/SECTIONPAGES.
export const pageCode=(code:string)=>/^PAGE(?:\s|\\|$)/i.test(code.trim());
export function pageRuns(runs:{marker:string;code:string}[]) {
  let start=-1,code="";
  const removed=new Set<number>();
  const message="중첩되거나 문단에 걸친 필드는 첫 쪽에서 자동으로 숨길 수 없습니다.";
  for (const [i,run] of runs.entries()) {
    if (run.marker==="begin") {
      if (start!==-1) throw Error(message);
      start=i;code="";
    }
    if (start!==-1) code+=run.code;
    if (run.marker==="end") {
      if (start===-1) throw Error(message);
      if (pageCode(code)) for(let j=start;j<=i;j++) removed.add(j);
      start=-1;
    }
  }
  if (start!==-1) throw Error(message);
  return removed;
}
