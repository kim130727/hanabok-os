import { useEffect, useState } from "react";
import { useOfficeStorage } from "../adapters/office/storage";
import { createOfficePresence, type PresenceState } from "../adapters/office/collaboration";

export interface CollaborationStatusProps {
  documentId: number;
  version: number;
  dirty: boolean;
  saving: boolean;
  failed: boolean;
}

export function CollaborationStatus({documentId, version, dirty, saving, failed}: CollaborationStatusProps) {
  const {collaboration} = useOfficeStorage();
  const [state, setState] = useState<PresenceState>({status:"waiting", sequence:-1, members:[]});
  useEffect(() => {
    if (!collaboration) return;
    const presence = createOfficePresence(documentId, version);
    let active = true;
    const offline = () => { if (active) setState(presence.disconnect()); };
    setState(presence.expire());
    let unsubscribe: (() => void) | undefined;
    try {
      unsubscribe = collaboration.subscribe(documentId, packet => {
        if (active) setState(presence.receive(packet));
      }, offline);
    } catch { offline(); }
    const timer = window.setInterval(() => setState(presence.expire()), 1000);
    return () => {
      active = false;
      window.clearInterval(timer);
      unsubscribe?.();
    };
  }, [collaboration, documentId, version]);

  const local = saving ? "저장 확인 중" : dirty ? failed ? "저장 실패 · 로컬 변경 있음" :
    collaboration ? "로컬 변경 · 서버 승인 대기" : "저장하지 않은 변경 있음" : "저장 대기 변경 없음";
  if (!collaboration) return dirty || saving ? <span role="status">{local}</span> : null;
  const labels = {
    waiting:"협업 연결 대기",
    online:"협업 중 · " + state.members.length + "개 창",
    offline:"협업 연결 끊김 · 다시 연결하세요",
    invalid:"잘못된 협업 정보 · 다시 연결하세요",
    mismatch:"협업 버전 불일치 · 사본 보관 후 다시 여세요",
  };
  const users = new Set(state.members.map(m => m.userId));
  return <details className="w-full min-w-0 rounded border border-slate-300 bg-white px-2 py-1 text-xs text-slate-800">
    <summary className="cursor-pointer focus-visible:outline-blue-700">
      <span role="status" className={state.status === "online" ? "text-blue-800" : "text-amber-900"}>
        {labels[state.status]} · {local}
      </span>
    </summary>
    <div className="mt-1 max-h-32 overflow-auto border-t border-slate-200 pt-1">
      문서 v{version} · 원격 {state.version == null ? "미확인" : "v" + state.version}
      {state.status === "online" && <> · {users.size}명 · 수신 순번 {state.sequence}</>}
      <ul aria-label="협업 참가자">
        {state.members.map((member, index) => <li key={member.sessionId} className="break-all">
          <span style={{color:member.color}}>● 창 {index + 1} · {member.name}</span>
          {" · "}{member.role === "editor" ? "편집 가능" : "읽기 전용"} · {member.selection ?? "선택 없음"}
        </li>)}
      </ul>
    </div>
  </details>;
}
