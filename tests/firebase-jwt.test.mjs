import test from "node:test";
import assert from "node:assert/strict";
import { verifyFirebaseIdToken } from "../functions/_lib/firebaseAuth.ts";

function toBase64Url(input) {
  const bytes = typeof input === "string" ? new TextEncoder().encode(input) : new Uint8Array(input);
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

async function createSignedJwt(payload, kid = "test-kid-1") {
  const keyPair = await crypto.subtle.generateKey(
    {
      name: "RSASSA-PKCS1-v1_5",
      modulusLength: 2048,
      publicExponent: new Uint8Array([1, 0, 1]),
      hash: "SHA-256",
    },
    true,
    ["sign", "verify"],
  );
  const publicJwk = { ...(await crypto.subtle.exportKey("jwk", keyPair.publicKey)), kid };
  const headerPart = toBase64Url(JSON.stringify({ alg: "RS256", typ: "JWT", kid }));
  const payloadPart = toBase64Url(JSON.stringify(payload));
  const signingInput = `${headerPart}.${payloadPart}`;
  const sig = await crypto.subtle.sign(
    "RSASSA-PKCS1-v1_5",
    keyPair.privateKey,
    new TextEncoder().encode(signingInput),
  );
  return {
    token: `${signingInput}.${toBase64Url(sig)}`,
    jwks: [publicJwk],
  };
}

test("정상적인 교회 Firebase ID Token을 검증한다", async () => {
  const now = 1798520000;
  const { token, jwks } = await createSignedJwt({
    aud: "saenuree3",
    iss: "https://securetoken.google.com/saenuree3",
    sub: "uid-admin-1",
    email: "admin@saenuree3.org",
    iat: now - 60,
    exp: now + 3600,
  });

  const verified = await verifyFirebaseIdToken(token, "saenuree3", { jwks, nowSeconds: now });
  assert.equal(verified.uid, "uid-admin-1");
  assert.equal(verified.projectId, "saenuree3");
  assert.equal(verified.email, "admin@saenuree3.org");
});

test("다른 교회(projectId 불일치)의 Firebase ID Token을 거부한다", async () => {
  const now = 1798520000;
  const { token, jwks } = await createSignedJwt({
    aud: "church-b",
    iss: "https://securetoken.google.com/church-b",
    sub: "uid-b-1",
    iat: now - 60,
    exp: now + 3600,
  });

  await assert.rejects(
    () => verifyFirebaseIdToken(token, "saenuree3", { jwks, nowSeconds: now }),
    /다른 교회의 Firebase 프로젝트/,
  );
});

test("만료된 토큰을 거부한다", async () => {
  const now = 1798520000;
  const { token, jwks } = await createSignedJwt({
    aud: "saenuree3",
    iss: "https://securetoken.google.com/saenuree3",
    sub: "uid-1",
    iat: now - 7200,
    exp: now - 10,
  });

  await assert.rejects(
    () => verifyFirebaseIdToken(token, "saenuree3", { jwks, nowSeconds: now }),
    /만료된 인증 토큰/,
  );
});
