export type MembersErrorCode =
  | "UNAUTHORIZED"
  | "FORBIDDEN"
  | "NOT_FOUND"
  | "CONFLICT"
  | "VALIDATION"
  | "NETWORK"
  | "UNKNOWN";

export class MembersApiError extends Error {
  readonly code: MembersErrorCode;
  readonly status?: number;

  constructor(code: MembersErrorCode, message: string, status?: number) {
    super(message);
    this.name = "MembersApiError";
    this.code = code;
    this.status = status;
  }
}

export function classifyError(err: unknown): { code: MembersErrorCode; message: string } {
  if (err instanceof MembersApiError) {
    return { code: err.code, message: err.message };
  }
  const msg = err instanceof Error ? err.message : String(err || "");
  if (msg === "CONFLICT" || msg.includes("CONFLICT") || msg.includes("409")) {
    return {
      code: "CONFLICT",
      message: "다른 곳에서 먼저 변경되었습니다. 최신 정보를 확인한 뒤 다시 시도해 주세요.",
    };
  }
  if (msg === "FORBIDDEN" || msg.includes("FORBIDDEN") || msg.includes("403")) {
    return { code: "FORBIDDEN", message: "접근 또는 수정 권한이 없습니다." };
  }
  if (msg === "UNAUTHORIZED" || msg.includes("UNAUTHORIZED") || msg.includes("401")) {
    return { code: "UNAUTHORIZED", message: "로그인이 필요하거나 세션이 만료되었습니다." };
  }
  if (msg === "NOT_FOUND" || msg.includes("NOT_FOUND") || msg.includes("404")) {
    return { code: "NOT_FOUND", message: "대상을 찾을 수 없습니다." };
  }
  if (msg.includes("연결") || msg.includes("Failed to fetch") || msg.includes("NETWORK")) {
    return { code: "NETWORK", message: "서버 연결에 실패했습니다. 잠시 후 다시 시도해 주세요." };
  }
  return { code: "UNKNOWN", message: msg || "요청 처리 중 오류가 발생했습니다." };
}
