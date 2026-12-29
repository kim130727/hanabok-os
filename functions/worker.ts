import { onRequestGet as lookupChurch } from "./api/church-lookup";
import { onRequestGet as onHealthGet } from "./api/health";
import { onRequestPost as onPresignPost } from "./api/storage/presign";
import { onRequestGet as onTenantGet } from "./api/tenants/[churchId]";
import type { WorkerEnv } from "./_lib/tenantConfig";

interface AssetsBinding {
  fetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response>;
}

interface Env extends WorkerEnv {
  ASSETS?: AssetsBinding;
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    const { pathname } = url;

    if (pathname === "/api/health") {
      if (request.method !== "GET") {
        return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      }
      return onHealthGet();
    }

    if (pathname === "/api/storage/presign") {
      if (request.method !== "POST") {
        return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      }
      return onPresignPost({ request, env });
    }

    if (pathname === "/api/church-lookup" && request.method === "GET") {
      return lookupChurch({ request, env });
    }

    const tenantMatch = /^\/api\/tenants\/([^/]+)$/.exec(pathname);
    if (tenantMatch) {
      if (request.method !== "GET") {
        return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      }
      let churchId = tenantMatch[1];
      try {
        churchId = decodeURIComponent(churchId);
      } catch {
        return Response.json({ error: "유효하지 않은 교회 식별자입니다." }, { status: 400 });
      }
      return onTenantGet({ params: { churchId }, env });
    }

    if (pathname.startsWith("/api/")) {
      return Response.json({ error: "Not Found" }, { status: 404 });
    }

    if (env.ASSETS) {
      return env.ASSETS.fetch(request);
    }

    return new Response("Not Found", { status: 404 });
  },
};
