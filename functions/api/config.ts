import { getUnifiedPublicFirebaseConfig, type WorkerEnv } from "../_lib/tenantConfig";

export const onRequestGet = ({ env }: { env: WorkerEnv }): Response => {
  const firebase = getUnifiedPublicFirebaseConfig(env);
  return Response.json(
    {
      mode: firebase ? "unified" : "standalone",
      firebase,
    },
    {
      headers: {
        "Cache-Control": "public, max-age=60",
      },
    },
  );
};
