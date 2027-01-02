const createWorker=()=>new Worker(new URL("./xlsxCalculation.worker.js",import.meta.url),
  {type:"module",name:"hanabok-calculation"});
class WorkerFailure extends Error {}

function attempt(input,signal,progress,create) {
  return new Promise((resolve,reject)=>{
    let worker,timer,settled=false;
    function finish(error,result) {
      if (settled) return;
      settled=true;
      clearTimeout(timer);
      signal.removeEventListener("abort",abort);
      if (worker) {
        worker.onmessage=worker.onerror=worker.onmessageerror=null;
        worker.terminate();
      }
      if (error) reject(error);
      else resolve(result);
    }
    const abort=()=>finish(signal.reason??new DOMException("계산 중지","AbortError"));
    const fail=()=>finish(new WorkerFailure("계산 작업을 복구할 수 없습니다. 원본을 유지합니다."));
    function watch() {
      clearTimeout(timer);
      timer=setTimeout(fail,120000);
    }
    if (signal.aborted) return abort();
    signal.addEventListener("abort",abort,{once:true});
    try {
      worker=create();
      worker.onerror=e=>{e.preventDefault();fail();};
      worker.onmessageerror=fail;
      worker.onmessage=({data})=>{
        if (settled) return;
        if (data?.type==="progress" && typeof data.update?.label==="string") {
          watch();
          progress(data.update);
        } else if (data?.type==="result" && data.bytes instanceof Uint8Array && data.bytes.length) {
          finish(null,data.bytes);
        } else if (data?.type==="invalid") {
          finish(Error(data.message));
        } else fail();
      };
      watch();
      // Structured clone keeps the editor snapshot intact for cancellation or retry.
      worker.postMessage(input);
    } catch {fail();}
  });
}

export async function runCalculation(bytes,active,request,signal,progress,create=createWorker) {
  const input={bytes,active,request};
  try {
    return await attempt(input,signal,progress,create);
  } catch (error) {
    if (signal.aborted || !(error instanceof WorkerFailure)) throw error;
    progress({label:"계산 작업 다시 시작"});
    return attempt(input,signal,progress,create);
  }
}
