import { getPublicTenant, type WorkerEnv } from "../../_lib/tenantConfig";

interface PagesContext {
  params: { churchId?: string };
  env: WorkerEnv;
}

export const onRequestGet = async (context: PagesContext): Promise<Response> => {
  const churchId = String(context.params.churchId ?? "").trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9-]{1,47}$/.test(churchId)) {
    return Response.json({ error: "유효하지 않은 교회 식별자입니다." }, { status: 400 });
  }

  const tenant = getPublicTenant(context.env, churchId);
  if (!tenant) {
    return Response.json({ error: "등록되지 않은 교회입니다." }, { status: 404 });
  }

  return Response.json(
    { tenant },
    {
      headers: {
        "Cache-Control": "public, max-age=60",
      },
    },
  );
};
