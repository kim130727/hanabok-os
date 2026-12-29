import type { RibbonAction } from "./ribbonCommands";
import type { CommandState } from "./commandAdapter";

const aliases:Record<string,string> = {
  bold:"볼드 진하게 굵은글씨 strong thick", italic:"이탤릭 기울이기 기울임꼴 emphasis",
  underline:"밑줄 긋기 언더라인 underscore", strikethrough:"가로줄 취소선 strike",
  copy:"복제 클립보드복사 duplicate", paste:"붙이기 클립보드붙여넣기",
  cut:"오려내기 잘라내기", pasteAsPlainText:"텍스트만 붙여넣기 pasteplaintext",
  insertImage:"이미지 사진 삽입 picture photo", insertLink:"하이퍼링크 연결 hyperlink url",
  insertTable:"표 만들기 테이블 table", print:"프린트 출력 인쇄 pdf",
  find:"검색 찾기 search", replace:"치환 바꾸기 substitute", findReplace:"검색 치환 search replace",
  alignment:"정렬 맞춤 align", textColor:"폰트색 글자색 fontcolor",
  highlightColor:"강조색 형광펜 highlight", clearFormatting:"서식 제거 resetformatting",
  zoom:"확대 축소 배율 magnify", bulletList:"목록 글머리 bullets",
  numberedList:"번호 목록 numbering", selectAll:"모두 선택 selectall",
  paragraphStyle:"문단 스타일 heading", lineSpacing:"줄 간격 행간",
  undo:"되돌리기 실행 취소", redo:"다시 실행 재실행",
};

const normalize=(text:string)=>text.normalize("NFKC").toLowerCase().replace(/[\s_-]+/g,"");

export function searchRibbon(actions:readonly RibbonAction[],query:string) {
  const term=normalize(query);
  if(!term) return [];
  return actions.filter(([label,id])=>[label,id,...(aliases[id]??"").split(" ")].some(text=>normalize(text).includes(term)));
}

export function disabledReason(state:CommandState|undefined,busy:boolean,allowed:boolean) {
  if(!allowed) return "읽기 전용 문서입니다. 편집 권한이 필요합니다.";
  if(busy) return "문서를 불러오거나 저장하는 중입니다.";
  if(!state) return "편집기가 준비되지 않았습니다.";
  if(!state.enabled) return state.disabledReason || "현재 선택 영역에서는 사용할 수 없습니다.";
  return "";
}

export function composing(event:KeyboardEvent) {
  return event.isComposing || event.keyCode===229;
}

// Ignore events from another workspace, detached tabs, dialogs and text entry controls.
export function editorShortcut(root:HTMLElement|null,event:KeyboardEvent) {
  if(!root?.isConnected || event.defaultPrevented || composing(event) || event.repeat) return false;
  const target=event.target;
  if(!(target instanceof Element) || !root.contains(target) || root.closest('[hidden],[inert],[aria-hidden="true"]')) return false;
  if(target.closest('input,textarea,select,[contenteditable]:not([contenteditable="false"]),[role="textbox"],[role="searchbox"]')) return false;
  const dialog=target.closest('dialog,[role="dialog"]');
  return (!dialog || dialog.contains(root)) && (root.matches('[role="dialog"]') || target.closest("[data-office-editor]")===root);
}

/** Combine steps from the same pre-edit snapshot into one SDK applyEdits history entry. */
export function applyCommandGroup<Step,Result>(
  editor:{applyEdits(request:{expectVersion:string;history:"separate";steps:readonly Step[]}):Promise<Result>},
  requests:readonly {expectVersion:string;steps:readonly Step[]}[],
  isActive:()=>boolean,
) {
  const version=requests[0]?.expectVersion;
  if(!version || requests.some(r=>r.expectVersion!==version || !r.steps.length))
    throw new Error("같은 문서 버전에서 준비한 편집 단계가 필요합니다.");
  if(!isActive()) throw new Error("현재 편집 탭에서만 실행할 수 있습니다.");
  return editor.applyEdits({expectVersion:version,history:"separate",steps:requests.flatMap(r=>r.steps)});
}
