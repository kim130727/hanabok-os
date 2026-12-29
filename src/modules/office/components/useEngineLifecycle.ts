import { useLayoutEffect, useMemo, useReducer } from "react";
import { canRetryEngine } from "../adapters/office/engineLifecycle";

export function useEngineLifecycle(bytes: Uint8Array | null, api: {current: unknown},
  reportError: (error: unknown) => void, setMessage: (message: string) => void) {
  const [, render] = useReducer(n => n + 1, 0);
  const session = useMemo(() => ({attempt:0, active:true, ready:false}), [bytes]);
  const attempt = session.attempt;
  useLayoutEffect(() => {
    session.active = true;
    return () => {
      session.active = false;
      api.current = null;
    };
  }, [session, api]);

  return {
    attempt,
    acceptReady() {
      if (!session.active || attempt !== session.attempt) return false;
      session.ready = true;
      return true;
    },
    onError(error: unknown) {
      if (!session.active || attempt !== session.attempt) return;
      if (canRetryEngine(error, session.ready, attempt)) {
        session.attempt++;
        setMessage("편집기 초기화 재시도 중…");
        render();
      } else reportError(error);
    },
  };
}
