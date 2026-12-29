import { inspectWithWorker, InspectionTimeout } from "./engineLifecycle";
import InspectionWorker from "./ooxmlInspection.worker?worker&inline";

type Format = "docx" | "xlsx" | "pptx";

async function inspect(buffer: ArrayBuffer, format: Format, signal: AbortSignal, original?: ArrayBuffer): Promise<string | null> {
  signal.throwIfAborted();
  try {
    return await inspectWithWorker(() => new InspectionWorker({name:"hanabok-ooxml"}),
      {buffer, format, original}, signal);
  } catch (error) {
    if (error instanceof InspectionTimeout) throw error;
    signal.throwIfAborted();
    // Hosts may disable blob workers in their content security policy.
    if (original !== undefined) {
      const { checkOfficeSave } = await import("./officeSaveGuard.js");
      signal.throwIfAborted();
      return checkOfficeSave(original, buffer, format);
    }
    const { inspectOoxmlPackage } = await import("./ooxmlPackage.js");
    signal.throwIfAborted();
    return inspectOoxmlPackage(new Uint8Array(buffer), format).errors[0] ?? null;
  }
}

export async function validateOfficeSave(original: ArrayBuffer, candidate: ArrayBuffer, format: Format, signal: AbortSignal) {
  try {
    const failure = await inspect(candidate, format, signal, original);
    if (failure === null) return;
    throw new Error(failure);
  } catch (error) {
    signal.throwIfAborted();
    if (error instanceof InspectionTimeout) throw error;
    const loss = error instanceof Error && /^[A-Z_]+_LOSS\b/.test(error.message);
    throw new Error(loss
      ? "정보 손실 위험으로 저장 중단. 파일 메뉴에서 편집본을 따로 저장하세요."
      : "파일 무결성을 확인할 수 없어 원본 저장을 중단했습니다.", { cause: error });
  }
}

/** Validate existing documents only. The host uses a zero-length buffer for new files. */
export async function validateOfficeOpen(buffer: ArrayBuffer, format: Format, signal: AbortSignal): Promise<Uint8Array> {
  const bytes = new Uint8Array(buffer);
  try {
    const failure = await inspect(buffer, format, signal);
    if (failure === null) return bytes;
    throw new Error(failure);
  } catch (error) {
    signal.throwIfAborted();
    if (error instanceof InspectionTimeout) throw error;
    const code = error instanceof Error ? error.message.split(":")[0] : "";
    const reason = code === "EXTERNAL_REL"
      ? "자동으로 불러올 수 없는 외부 연결이 있습니다."
      : code === "XML_DEPTH" || code === "XML_SECURITY"
      ? "허용하지 않는 XML 선언 또는 중첩 구조입니다."
      : code === "IMAGE_LIMIT"
      ? "그림 형식 또는 크기가 허용 범위를 벗어났습니다."
      : code === "ZIP_BOMB_GUARD"
      ? "압축 해제 안전 한도를 초과했습니다."
      : code === "FORMAT_MISMATCH"
        ? "확장자와 실제 문서 형식이 다릅니다."
        : code === "ZIP_ENCRYPTED"
          ? "암호화된 ZIP은 지원하지 않습니다."
          : "문서 패키지가 손상되었거나 지원하지 않는 구조입니다.";
    throw new Error(`${format.toUpperCase()} 파일을 열 수 없습니다. ${reason}`, { cause: error });
  }
}
