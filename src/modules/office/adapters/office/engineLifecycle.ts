export function canRetryEngine(error: unknown, ready: boolean, attempt: number) {
  if (ready || attempt !== 0) return false;
  const message = error instanceof Error ? error.message : String(error);
  return /wasm|webassembly|instantiateStreaming|failed to construct ['"]?worker|worker initialization/i.test(message);
}

export class InspectionTimeout extends Error {
  constructor() { super("문서 검사 시간이 초과되었습니다. 다시 시도하세요."); }
}

/** One worker per request. Never transfer ownership of the host's original bytes. */
export async function inspectWithWorker(create: () => Worker, payload: unknown, signal: AbortSignal, timeoutMs = 30000) {
  signal.throwIfAborted();
  const worker = create();
  let timer: ReturnType<typeof setTimeout> | undefined;
  let abort: () => void = () => {};
  try {
    return await new Promise<string | null>((resolve, reject) => {
      abort = () => reject(signal.reason);
      signal.addEventListener("abort", abort, {once:true});
      timer = setTimeout(() => reject(new InspectionTimeout()), timeoutMs);
      worker.onmessage = event => {
        if (event.data === null || typeof event.data === "string") resolve(event.data);
        else reject(new Error("Invalid inspection response"));
      };
      worker.onerror = event => { event.preventDefault(); reject(new Error("Worker unavailable")); };
      worker.onmessageerror = () => reject(new Error("Worker message error"));
      worker.postMessage(payload);
    });
  } finally {
    clearTimeout(timer);
    signal.removeEventListener("abort", abort);
    worker.onmessage = worker.onmessageerror = worker.onerror = null;
    worker.terminate();
  }
}
