import { inspectOoxmlPackage } from "./ooxmlPackage.js";
import { checkOfficeSave } from "./officeSaveGuard.js";

self.onmessage = ({ data }: MessageEvent<{ buffer: ArrayBuffer; original?: ArrayBuffer; format: "docx" | "xlsx" | "pptx" }>) => {
  try {
    if (data.original !== undefined) {
      self.postMessage(checkOfficeSave(data.original, data.buffer, data.format));
      return;
    }
    const report = inspectOoxmlPackage(new Uint8Array(data.buffer), data.format);
    self.postMessage(report.errors[0] ?? null);
  } catch (error) {
    self.postMessage(error instanceof Error ? error.message : "INVALID_ZIP");
  }
};
