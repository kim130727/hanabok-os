export const modes={
  readOnly:"읽기 전용",comments:"댓글만 허용",trackedChanges:"변경 추적만 허용",forms:"양식 채우기만 허용",none:"서식 제한",
};
export type Mode=keyof typeof modes;
export const enabled=(v:string)=>["1","true","on"].includes(v);
const flag=(v:string)=>!v||enabled(v)||["0","false","off"].includes(v);
export function modeOf(edit:string):Mode|undefined {
  return Object.prototype.hasOwnProperty.call(modes,edit)?edit as Mode:undefined;
}
export type State={
  active:boolean;mode?:Mode;format:boolean;known:boolean;range:boolean;tracking:boolean;
};
export function policy(edit:string,enforce:string,format:string,extra:boolean,range:boolean,tracking:boolean):State {
  const mode=modeOf(edit||"none");
  const active=enabled(enforce)||!flag(enforce)||extra;
  return {active,mode,range,tracking,format:enabled(format),
    known:!!mode&&!extra&&flag(enforce)&&flag(format)&&(mode!=="none"||enabled(format))};
}
export function permissions(state:State,host:boolean) {
  const supported=host&&state.known;
  const limited=supported&&state.active&&!state.range;
  return {
    apply:host&&!state.active&&!state.range,
    release:supported&&state.active,
    comment:limited&&state.mode==="comments"&&!state.tracking,
    plain:limited&&state.mode==="none"&&!state.tracking,
    tracked:limited&&state.mode==="trackedChanges",
    form:limited&&state.mode==="forms"&&!state.tracking,
    region:supported&&state.active&&state.mode==="readOnly"&&state.range&&!state.tracking,
  };
}
export function validateText(value:string) {
  if (value.length>32767||/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(value))
    throw Error("줄 바꿈이나 제어 문자 없이 32,767자 이내로 입력하세요.");
}
export function validateRelease(allowed:boolean,confirmed:boolean) {
  if (!allowed||!confirmed) throw Error("해제할 수 있는 보호인지 확인하고 해제에 동의하세요.");
}
export function protectionLabel(state:State) {
  if (!state.known||!state.mode) return "추가 보호 설정 · 보기만 가능";
  return modes[state.mode]+(state.mode!=="none"&&state.format?" · 서식 제한":"")+(state.range?" · 편집 허용 영역 있음":"");
}
