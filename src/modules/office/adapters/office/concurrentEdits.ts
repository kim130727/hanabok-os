/** Operations use stable IDs and offsets in a common base revision. */
export type OfficeEdit =
  | { kind: "insert"; paragraphId: string; offset: number }
  | { kind: "delete"; paragraphId: string; start: number; end: number }
  | { kind: "cell"; sheetId: string; address: string; value: string | number | boolean | null }
  | { kind: "move"; slideId: string; objectId: string; x: number; y: number }
  | { kind: "deleteSlide"; slideId: string }
  | { kind: "reorder"; order: readonly string[] };

export const editLabels = Object.freeze({
  paragraph: "같은 문단의 같은 위치에 글을 삽입했습니다.",
  overlap: "문단의 삭제 범위가 다른 편집과 겹칩니다.",
  cell: "같은 셀에 서로 다른 값을 입력했습니다.",
  separate: "서로 다른 셀을 편집했습니다. 두 변경을 원본에 반영할 수 있는지 확인하세요.",
  move: "같은 개체를 서로 다른 위치로 이동했습니다.",
  removed: "삭제된 슬라이드에 다른 변경이 있습니다.",
  order: "슬라이드 순서를 서로 다르게 변경했습니다.",
  equivalent: "두 편집의 결과가 같습니다.",
  independent: "편집 위치가 다릅니다. 최신 버전을 확인하세요.",
  stale: "기준 버전이 다르거나 편집 정보를 확인할 수 없습니다.",
});
export type EditDetail = keyof typeof editLabels;

export function readEditDetail(error: unknown): EditDetail | undefined {
  const code = (error as { editDetail?: unknown } | null)?.editDetail;
  return typeof code === "string" && Object.prototype.hasOwnProperty.call(editLabels, code)
    ? code as EditDetail : undefined;
}

function address(input: string) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/.exec(input.trim().toUpperCase());
  if (!match || Number(match[2]) > 1048576 || (match[1].length === 3 && match[1] > "XFD")) return;
  return match[1] + match[2];
}

export interface RevisionEdit { documentId: string; base: string; edit: OfficeEdit }

export function compareOfficeEdits(local: RevisionEdit, remote: RevisionEdit): EditDetail {
  if (!local.documentId || local.documentId !== remote.documentId || !local.base || local.base !== remote.base)
    return "stale";
  const a = local.edit, b = remote.edit;
  if (a.kind === "cell" && b.kind === "cell") {
    const left = address(a.address), right = address(b.address);
    if (!left || !right || !a.sheetId || !b.sheetId) return "stale";
    if (a.sheetId !== b.sheetId || left !== right) return "separate";
    return a.value === b.value ? "equivalent" : "cell";
  }
  if ("paragraphId" in a && "paragraphId" in b) {
    for (const op of [a, b]) {
      const offsets = op.kind === "insert" ? [op.offset] : [op.start, op.end];
      if (!op.paragraphId || offsets.some(n => !Number.isSafeInteger(n) || n < 0)
        || (op.kind === "delete" && op.start >= op.end)) return "stale";
    }
    if (a.paragraphId !== b.paragraphId) return "independent";
    if (a.kind === "insert" && b.kind === "insert")
      return a.offset === b.offset ? "paragraph" : "independent";
    if (a.kind === "delete" && b.kind === "delete") {
      if (a.start === b.start && a.end === b.end) return "equivalent";
      return a.start < b.end && b.start < a.end ? "overlap" : "independent";
    }
    const range = a.kind === "delete" ? a : b;
    const point = a.kind === "insert" ? a : b;
    if (range.kind === "delete" && point.kind === "insert")
      return point.offset >= range.start && point.offset < range.end ? "overlap" : "independent";
  }
  if (a.kind === "deleteSlide" || b.kind === "deleteSlide") {
    const removed = a.kind === "deleteSlide" ? a : b;
    const other = removed === a ? b : a;
    if (removed.kind !== "deleteSlide") return "stale";
    if (other.kind === "reorder") return other.order.includes(removed.slideId) ? "removed" : "independent";
    if ("slideId" in other && other.slideId === removed.slideId)
      return other.kind === "deleteSlide" ? "equivalent" : "removed";
  }
  if (a.kind === "move" && b.kind === "move" && a.slideId === b.slideId && a.objectId === b.objectId)
    return a.x === b.x && a.y === b.y ? "equivalent" : "move";
  if (a.kind === "reorder" && b.kind === "reorder")
    return a.order.length === b.order.length && a.order.every((id, i) => id === b.order[i]) ? "equivalent" : "order";
  return "independent";
}

/** One immutable message per sequence in a document stream. Recreate after resync. */
export function createRemoteInbox<T>(stream: string, cursor = 0) {
  if (!stream || !Number.isSafeInteger(cursor) || cursor < 0) throw new RangeError("Invalid stream cursor");
  const pending = new Map<number, {id: string; value: T}>();
  const seen = new Set<string>();
  let stale = false;
  return (message: {stream: string; sequence: number; id: string; value: T}) => {
    const ready: T[] = [];
    const { sequence, id, value } = message;
    if (message.stream !== stream) return { status: "foreign", cursor, ready } as const;
    if (!id || !Number.isSafeInteger(sequence) || sequence < 1 || sequence - cursor > 256 ||
        (pending.has(sequence) && pending.get(sequence)?.id !== id)) stale = true;
    if (stale) return { status: "resync", cursor, ready } as const;
    if (sequence <= cursor || pending.has(sequence)) return { status: "duplicate", cursor, ready } as const;
    if (seen.size >= 8192) {
      stale = true;
      return { status: "resync", cursor, ready } as const;
    }
    pending.set(sequence, {id, value});
    while (pending.has(cursor + 1)) {
      const next = pending.get(++cursor)!;
      pending.delete(cursor);
      if (!seen.has(next.id)) {
        seen.add(next.id);
        ready.push(next.value);
      }
    }
    return { status: pending.size ? "gap" : "current", cursor, ready } as const;
  };
}

function wait(ms: number, signal: AbortSignal) {
  return new Promise<void>((resolve, reject) => {
    function abort() {
      clearTimeout(timer);
      reject(signal.reason);
    }
    const timer = setTimeout(() => {
      signal.removeEventListener("abort", abort);
      resolve();
    }, ms);
    signal.addEventListener("abort", abort, {once: true});
    if (signal.aborted) abort();
  });
}

/** Only for idempotent reads or reconnects. Never replay a save. */
export async function retryOfficeRead<T>(read: () => Promise<T>, signal: AbortSignal, pause = wait): Promise<T> {
  for (let attempt = 0; ; attempt++) {
    signal.throwIfAborted();
    try {
      return await read();
    } catch (error) {
      const e = error as {status?: number; code?: string} | null;
      const transient = e?.status != null ? [408, 429, 500, 502, 503, 504].includes(e.status)
        : e?.code === "NETWORK" || error instanceof TypeError && /fetch|network/i.test(error.message);
      if (!transient || attempt >= 3) throw error;
      await pause(Math.floor((250 + Math.random() * 250) * 2 ** attempt), signal);
    }
  }
}
