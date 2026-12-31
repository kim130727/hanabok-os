import {
  handleAcceptInvitation,
  handleChurchAdminOverview,
  handleCreateInvitation,
  handleDeleteChurchRole,
  handleSearchChurchMembers,
  handleUpdateChurchAccess,
  handleUpsertApprovalPolicy,
  handleUpsertChurchRole,
} from "./api/admin/church";
import {
  handleBootstrapAdmin,
  handleCreateChurch,
  handleListChurches,
  handlePlatformAuditLogs,
  handleUpdateChurchStatus,
} from "./api/admin/platform";
import {
  handleConfirmPayment,
  handleDecideApproval,
  handleListApprovals,
  handleReassignApproval,
  handleSubmitApproval,
} from "./api/approvals";
import { onRequestGet as lookupChurch } from "./api/church-lookup";
import { onRequestGet as onConfigGet } from "./api/config";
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

function decodeSegment(raw: string): string | null {
  try {
    return decodeURIComponent(raw);
  } catch {
    return null;
  }
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    const { pathname } = url;
    const method = request.method;

    if (pathname === "/api/health") {
      if (method !== "GET") return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      return onHealthGet();
    }

    if (pathname === "/api/config") {
      if (method !== "GET") return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      return onConfigGet({ env });
    }

    if (pathname === "/api/storage/presign") {
      if (method !== "POST") return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      return onPresignPost({ request, env });
    }

    if (pathname === "/api/church-lookup" && method === "GET") {
      return lookupChurch({ request, env });
    }

    const tenantMatch = /^\/api\/tenants\/([^/]+)$/.exec(pathname);
    if (tenantMatch) {
      if (method !== "GET") return Response.json({ error: "Method Not Allowed" }, { status: 405 });
      const churchId = decodeSegment(tenantMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 식별자입니다." }, { status: 400 });
      return onTenantGet({ params: { churchId }, env });
    }

    // --- 플랫폼 최고관리자 API (/api/admin/...) ---
    if (pathname === "/api/admin/bootstrap" && method === "POST") {
      return handleBootstrapAdmin({ request, env });
    }
    if (pathname === "/api/admin/churches") {
      if (method === "GET") return handleListChurches({ request, env });
      if (method === "POST") return handleCreateChurch({ request, env });
      return Response.json({ error: "Method Not Allowed" }, { status: 405 });
    }
    const adminChurchMatch = /^\/api\/admin\/churches\/([^/]+)$/.exec(pathname);
    if (adminChurchMatch && method === "PATCH") {
      const churchId = decodeSegment(adminChurchMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      return handleUpdateChurchStatus({ request, env }, churchId);
    }
    if (pathname === "/api/admin/audit-logs" && method === "GET") {
      return handlePlatformAuditLogs({ request, env });
    }

    // --- 교회 관리자 API (/api/churches/:churchId/admin/...) ---
    const churchOverviewMatch = /^\/api\/churches\/([^/]+)\/admin\/overview$/.exec(pathname);
    if (churchOverviewMatch && method === "GET") {
      const churchId = decodeSegment(churchOverviewMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      return handleChurchAdminOverview({ request, env }, churchId);
    }

    const memberSearchMatch = /^\/api\/churches\/([^/]+)\/admin\/members\/search$/.exec(pathname);
    if (memberSearchMatch && method === "GET") {
      const churchId = decodeSegment(memberSearchMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      return handleSearchChurchMembers({ request, env }, churchId);
    }

    const inviteCreateMatch = /^\/api\/churches\/([^/]+)\/admin\/invitations$/.exec(pathname);
    if (inviteCreateMatch && method === "POST") {
      const churchId = decodeSegment(inviteCreateMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      return handleCreateInvitation({ request, env }, churchId);
    }

    const inviteAcceptMatch = /^\/api\/churches\/([^/]+)\/invitations\/accept$/.exec(pathname);
    if (inviteAcceptMatch && method === "POST") {
      const churchId = decodeSegment(inviteAcceptMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      return handleAcceptInvitation({ request, env }, churchId);
    }

    const accessUpdateMatch = /^\/api\/churches\/([^/]+)\/admin\/access\/([^/]+)$/.exec(pathname);
    if (accessUpdateMatch && method === "PUT") {
      const churchId = decodeSegment(accessUpdateMatch[1]);
      const targetUid = decodeSegment(accessUpdateMatch[2]);
      if (!churchId || !targetUid) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      return handleUpdateChurchAccess({ request, env }, churchId, targetUid);
    }

    const policyMatch = /^\/api\/churches\/([^/]+)\/admin\/approval-policies\/([^/]+)$/.exec(pathname);
    if (policyMatch && method === "PUT") {
      const churchId = decodeSegment(policyMatch[1]);
      const policyId = decodeSegment(policyMatch[2]);
      if (!churchId || !policyId) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      return handleUpsertApprovalPolicy({ request, env }, churchId, policyId);
    }

    const roleMatch = /^\/api\/churches\/([^/]+)\/admin\/roles\/([^/]+)$/.exec(pathname);
    if (roleMatch) {
      const churchId = decodeSegment(roleMatch[1]);
      const roleId = decodeSegment(roleMatch[2]);
      if (!churchId || !roleId) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      if (method === "PUT") return handleUpsertChurchRole({ request, env }, churchId, roleId);
      if (method === "DELETE") return handleDeleteChurchRole({ request, env }, churchId, roleId);
      return Response.json({ error: "Method Not Allowed" }, { status: 405 });
    }

    // --- 전자결재 및 ERP 지급 확정 API ---
    const approvalsMatch = /^\/api\/churches\/([^/]+)\/approvals$/.exec(pathname);
    if (approvalsMatch) {
      const churchId = decodeSegment(approvalsMatch[1]);
      if (!churchId) return Response.json({ error: "유효하지 않은 교회 ID입니다." }, { status: 400 });
      if (method === "GET") return handleListApprovals({ request, env }, churchId);
      if (method === "POST") return handleSubmitApproval({ request, env }, churchId);
      return Response.json({ error: "Method Not Allowed" }, { status: 405 });
    }

    const decisionMatch = /^\/api\/churches\/([^/]+)\/approvals\/([^/]+)\/decision$/.exec(pathname);
    if (decisionMatch && method === "POST") {
      const churchId = decodeSegment(decisionMatch[1]);
      const approvalId = decodeSegment(decisionMatch[2]);
      if (!churchId || !approvalId) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      return handleDecideApproval({ request, env }, churchId, approvalId);
    }

    const reassignMatch = /^\/api\/churches\/([^/]+)\/approvals\/([^/]+)\/reassign$/.exec(pathname);
    if (reassignMatch && method === "POST") {
      const churchId = decodeSegment(reassignMatch[1]);
      const approvalId = decodeSegment(reassignMatch[2]);
      if (!churchId || !approvalId) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      return handleReassignApproval({ request, env }, churchId, approvalId);
    }

    const paymentConfirmMatch = /^\/api\/churches\/([^/]+)\/erp\/payments\/([^/]+)\/confirm$/.exec(pathname);
    if (paymentConfirmMatch && method === "POST") {
      const churchId = decodeSegment(paymentConfirmMatch[1]);
      const expenseId = decodeSegment(paymentConfirmMatch[2]);
      if (!churchId || !expenseId) return Response.json({ error: "유효하지 않은 경로입니다." }, { status: 400 });
      return handleConfirmPayment({ request, env }, churchId, expenseId);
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
