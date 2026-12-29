import test from "node:test";
import assert from "node:assert/strict";
import { createS3PresignedUrl, sanitizeObjectKey } from "../functions/_lib/s3Signer.ts";

test("Backblaze B2 S3 호환 Presigned URL을 AWS SigV4로 생성한다", async () => {
  const res = await createS3PresignedUrl({
    endpoint: "https://s3.us-west-004.backblazeb2.com",
    region: "us-west-004",
    bucket: "saenuree3-private",
    accessKeyId: "004testkey",
    secretAccessKey: "K004secretkey",
    method: "PUT",
    objectKey: "office/2026/주보 초안.docx",
    expiresInSeconds: 300,
    now: new Date("2026-12-29T07:00:00.000Z"),
  });

  const url = new URL(res.url);
  assert.equal(url.origin, "https://s3.us-west-004.backblazeb2.com");
  assert.ok(url.pathname.startsWith("/saenuree3-private/office/2026/"));
  assert.equal(url.searchParams.get("X-Amz-Algorithm"), "AWS4-HMAC-SHA256");
  assert.equal(
    url.searchParams.get("X-Amz-Credential"),
    "004testkey/20261229/us-west-004/s3/aws4_request",
  );
  assert.equal(url.searchParams.get("X-Amz-Date"), "20261229T070000Z");
  assert.equal(url.searchParams.get("X-Amz-Expires"), "300");
  assert.match(url.searchParams.get("X-Amz-Signature") ?? "", /^[0-9a-f]{64}$/);
});

test("Cloudflare R2 S3 호환 Presigned URL도 동일하게 생성한다", async () => {
  const res = await createS3PresignedUrl({
    endpoint: "https://abc123.r2.cloudflarestorage.com",
    region: "auto",
    bucket: "church-a-files",
    accessKeyId: "r2access",
    secretAccessKey: "r2secret",
    method: "GET",
    objectKey: "receipts/2026/001.pdf",
    now: new Date("2026-12-29T07:00:00.000Z"),
  });

  const url = new URL(res.url);
  assert.equal(url.origin, "https://abc123.r2.cloudflarestorage.com");
  assert.equal(url.pathname, "/church-a-files/receipts/2026/001.pdf");
  assert.equal(
    url.searchParams.get("X-Amz-Credential"),
    "r2access/20261229/auto/s3/aws4_request",
  );
});

test("객체 키 경로 탐색(..) 및 백슬래시를 차단한다", () => {
  assert.equal(sanitizeObjectKey("/office/a.docx"), "office/a.docx");
  assert.throws(() => sanitizeObjectKey("../other-church/secret.pdf"));
  assert.throws(() => sanitizeObjectKey("office\\secret.pdf"));
  assert.throws(() => sanitizeObjectKey(""));
});
