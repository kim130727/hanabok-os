import type { ServerTenantPublicConfig, WorkerEnv } from "../_lib/tenantConfig";

export function onRequestGet({ request, env }: { request: Request; env: WorkerEnv }): Response {
  const value = new URL(request.url).searchParams.get("name")?.trim().toLowerCase();
  if (!value || value.length < 2 || value.length > 100) return Response.json({}, { status: 400 });
  try {
    const records: ServerTenantPublicConfig[] = Object.values(JSON.parse(env.TENANT_PUBLIC_JSON || "{}"));
    const matches = records.filter(t => t.id !== "demo" && (t.id === value || t.name.toLowerCase() === value));
    if (matches.length !== 1) return Response.json({}, { status: matches.length ? 409 : 404 });
    return Response.json({ id: matches[0].id });
  } catch {
    return Response.json({}, { status: 503 });
  }
}
