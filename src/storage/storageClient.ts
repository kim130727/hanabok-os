export interface PresignResponse {
  url: string;
  expiresAt: string;
  method: "GET" | "PUT" | "DELETE";
  objectKey: string;
  provider: "b2" | "r2";
  uid: string;
}

export interface TenantStorageClient {
  uploadObject(objectKey: string, data: Blob | Uint8Array, contentType?: string): Promise<void>;
  downloadObject(objectKey: string): Promise<Uint8Array>;
  deleteObject(objectKey: string): Promise<void>;
}

/**
 * 하나복 공용 Worker(/api/storage/presign)를 통해
 * 교회별 비공개 Backblaze B2 / Cloudflare R2 버킷에 안전하게 파일을 송수신합니다.
 */
export function createTenantStorageClient(
  churchId: string,
  getIdToken: () => Promise<string | null>,
): TenantStorageClient {
  async function requestPresign(
    method: "GET" | "PUT" | "DELETE",
    objectKey: string,
  ): Promise<PresignResponse> {
    const token = await getIdToken();
    if (!token) {
      throw new Error("파일 저장소 접근을 위해 로그인이 필요합니다.");
    }
    const res = await fetch("/api/storage/presign", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${token}`,
      },
      body: JSON.stringify({ churchId, objectKey, method }),
    });
    const payload = (await res.json()) as PresignResponse & { error?: string };
    if (!res.ok) {
      throw new Error(payload.error ?? "저장소 서명 URL 발급에 실패했습니다.");
    }
    return payload;
  }

  return {
    async uploadObject(objectKey, data, contentType = "application/octet-stream") {
      const signed = await requestPresign("PUT", objectKey);
      const body =
        data instanceof Uint8Array
          ? new Blob([data as BlobPart], { type: contentType })
          : data;
      const uploadRes = await fetch(signed.url, {
        method: "PUT",
        headers: { "Content-Type": contentType },
        body,
      });
      if (!uploadRes.ok) {
        throw new Error(`파일 업로드 실패 (HTTP ${uploadRes.status})`);
      }
    },

    async downloadObject(objectKey) {
      const signed = await requestPresign("GET", objectKey);
      const downloadRes = await fetch(signed.url, { method: "GET" });
      if (!downloadRes.ok) {
        throw new Error(`파일 다운로드 실패 (HTTP ${downloadRes.status})`);
      }
      return new Uint8Array(await downloadRes.arrayBuffer());
    },

    async deleteObject(objectKey) {
      const signed = await requestPresign("DELETE", objectKey);
      const deleteRes = await fetch(signed.url, { method: "DELETE" });
      if (!deleteRes.ok && deleteRes.status !== 404) {
        throw new Error(`파일 삭제 실패 (HTTP ${deleteRes.status})`);
      }
    },
  };
}
