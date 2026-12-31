import type { ChurchAccessGrant, HanabokModuleId } from "./types";

/**
 * 사용자의 교회 권한(`permissions` 또는 레거시 `roles`)으로
 * 특정 OS 최상위 앱(Office · 전자결재 · ERP · Members)에 접근할 수 있는지 판별합니다.
 */
export function canAccessModule(
  access: ChurchAccessGrant | null | undefined,
  moduleId: HanabokModuleId,
  isDemo = false,
): boolean {
  if (isDemo) return true;
  if (!access || !access.active) return false;

  const perms = access.permissions;
  if (Array.isArray(perms) && perms.length > 0) {
    if (perms.includes("admin.manage")) return true;
    if (moduleId === "office") {
      return perms.includes("office.read") || perms.includes("office.write");
    }
    if (moduleId === "approvals") {
      return perms.includes("erp.expense.create") || perms.includes("erp.approval.decide");
    }
    if (moduleId === "erp") {
      return (
        perms.includes("erp.budget.read") ||
        perms.includes("erp.budget.write") ||
        perms.includes("erp.payment.confirm")
      );
    }
    if (moduleId === "members") {
      return (
        perms.includes("members.read") ||
        perms.includes("members.write") ||
        perms.includes("members.export")
      );
    }
    return false;
  }

  // 레거시 roles 필드 호환 (permissions 필드가 아직 없는 기존 access 문서)
  const roles = access.roles ?? [];
  if (roles.includes("CHURCH_ADMIN")) return true;
  if (moduleId === "office" || moduleId === "approvals") return true;
  if (moduleId === "erp") return roles.includes("FINANCE");
  if (moduleId === "members") return roles.includes("PASTOR") || roles.includes("MINISTER");
  return false;
}
