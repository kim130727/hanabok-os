export const onRequestGet = async (): Promise<Response> => {
  return Response.json({
    ok: true,
    service: "hanabok-os",
    architecture: "multi-tenant-v2",
    timestamp: new Date().toISOString(),
  });
};
