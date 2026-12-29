import type { OfficeSession } from "../../serverAccess";

export type SessionEnd = "logout" | "expired" | "account-changed" | "permissions-changed";
export type SessionState = "active" | SessionEnd;

/** One lifetime per authenticated host session. End it before switching credentials. */
export function createOfficeSession(identity: OfficeSession) {
  const { organizationId, userId, permissionVersion } = identity;
  if (![organizationId, userId, permissionVersion].every(Number.isSafeInteger) ||
      organizationId <= 0 || userId <= 0 || permissionVersion < 0)
    throw new Error("인증된 조직·회원·권한 버전이 필요합니다.");

  const controller = new AbortController();
  let state: SessionState = "active";
  function end(reason: SessionEnd = "logout") {
    if (controller.signal.aborted) return;
    state = reason;
    controller.abort(reason);
  }
  function verify(next: OfficeSession | null) {
    if (!next || (next.expiresAt !== undefined && (!Number.isFinite(next.expiresAt) || Date.now() >= next.expiresAt))) end("expired");
    else if (next.organizationId !== organizationId || next.userId !== userId) end("account-changed");
    else if (next.permissionVersion !== permissionVersion) end("permissions-changed");
    return !controller.signal.aborted;
  }
  return Object.freeze({
    scope: JSON.stringify(["host", organizationId, userId, permissionVersion]),
    signal: controller.signal,
    getState: () => state,
    subscribe(listener: () => void) {
      controller.signal.addEventListener("abort", listener);
      return () => controller.signal.removeEventListener("abort", listener);
    },
    end,
    verify,
  });
}

export type OfficeSessionController = ReturnType<typeof createOfficeSession>;
