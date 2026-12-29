import { useEffect, useState } from "react";
import { freezeApproval, verifyApproval, type ApprovalRecord, type OfficeApprovalPort } from "../adapters/office/approval";
import type { OfficeWorkspacePort } from "../adapters/office/storage";
import type { OfficeDocumentItem } from "../types/office";

export function ApprovalHistory({port,api,doc,editable}:{
  port:OfficeApprovalPort;api:OfficeWorkspacePort;doc:OfficeDocumentItem;editable:boolean;
}) {
  const [record,setRecord]=useState<ApprovalRecord|null>();
  const [error,setError]=useState("");
  const [busy,setBusy]=useState(false);
  const [refresh,setRefresh]=useState(0);
  useEffect(()=>{
    let active=true;
    setRecord(undefined);
    setError("");
    port.get(doc.id).then(value=>value && verifyApproval(value,doc.id))
      .then(value=>{if(active)setRecord(value);})
      .catch(()=>{if(active)setError("결재 상태 또는 고정본을 확인하지 못했습니다.");});
    return ()=>{active=false;};
  },[port,doc.id,refresh]);
  async function run(action:()=>Promise<void>) {
    setBusy(true);
    try {
      await action();
      setRecord(undefined);
      setRefresh(n=>n+1);
    } catch(e) {
      setRecord(undefined);
      setError(e instanceof Error ? e.message : "결재 요청 실패");
    } finally {setBusy(false);}
  }
  const button="border rounded bg-white px-2 py-1 text-blue-900 disabled:opacity-50";
  return <section aria-label="전자결재" className="rounded border border-blue-200 bg-blue-50 p-3 space-y-2">
    <h3 className="font-semibold">전자결재{port.simulation?" · 모의 결재":""}</h3>
    {error && <p role="alert">{error}</p>}
    {record===null && (editable ? <>
      <p>저장한 v{doc.version}을 고정합니다. 저장하지 않은 변경은 제외됩니다.</p>
      <button type="button" data-command-id="core.216" className={button} disabled={busy}
        onClick={()=>run(async()=>port.submit(await freezeApproval(api,doc)))}>저장본 상신</button>
    </> : <p>상신된 문서가 없습니다.</p>)}
    {record && <>
      <p data-command-id="core.218" role="status">{record.status==="pending"?"결재 대기":"승인 완료"} · 고정본 v{record.version}</p>
      <p data-command-id="core.217">현재 문서 v{doc.version} · 편집해도 고정본은 유지됩니다.</p>
      <details data-command-id="core.220">
        <summary className="cursor-pointer">고정본 읽기 전용 미리보기</summary>
        <p className="break-all">{record.title} · SHA-256 {record.sha256}</p>
        {["TXT","HTML","MD"].includes(record.format)
          ? <pre className="whitespace-pre-wrap break-all max-h-48 overflow-auto bg-white p-2">{new TextDecoder().decode(record.bytes)}</pre>
          : port.previewBinary ? <button type="button" className={button} onClick={()=>port.previewBinary!(structuredClone(record))}>호스트 미리보기</button>
          : <p>이 형식은 호스트 미리보기가 필요합니다.</p>}
      </details>
      {record.status==="pending" && editable && record.canCancel &&
        <button type="button" className={button} data-command-id="core.219" disabled={busy}
          onClick={()=>run(()=>port.cancel(doc.id,record.id))}>상신 취소</button>}
    </>}
    <button type="button" className={button} disabled={busy} onClick={()=>setRefresh(n=>n+1)}>결재 상태 갱신</button>
  </section>;
}
