import type { OfficeFilePort } from "../../contracts/ports";

export async function fileSha256(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", new Uint8Array(bytes));
  return Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, "0")).join("");
}

/** An immutable snapshot is published only after hashing and checking the latest version. */
export function createMemoryOfficeFilePort(initial: Uint8Array): OfficeFilePort {
  let state = { bytes: new Uint8Array(initial), version: 1, sha256: "" };
  return {
    async read() {
      const current = state;
      const buffer = current.bytes.slice().buffer;
      if (current.sha256 && await fileSha256(new Uint8Array(buffer)) !== current.sha256)
        throw new Error("FILE_HASH_MISMATCH");
      return { buffer, etag: String(current.version) };
    },
    async save(bytes, expectedEtag) {
      const candidate = new Uint8Array(bytes);
      const sha256 = await fileSha256(candidate);
      if (expectedEtag === String(state.version - 1) && state.sha256 === sha256)
        return { version: state.version, etag: String(state.version), sha256 };
      if (expectedEtag !== String(state.version)) throw new Error("CONFLICT: 원본 버전이 변경되었습니다.");
      state = { bytes: candidate, version: state.version + 1, sha256 };
      return { version: state.version, etag: String(state.version), sha256 };
    },
  };
}
