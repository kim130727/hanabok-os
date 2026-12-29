import type { OfficeWorkspacePort } from "./adapters/office/storage";
import type { OfficeDocumentItem } from "./types/office";

/** Server-only input. Resolve identity from the authenticated request, never the document payload. */
export interface OfficeSession {
  organizationId: number;
  userId: number;
  permissionVersion: number;
  expiresAt?: number; // Host-verified Unix milliseconds
}

export interface OfficeMembership extends OfficeSession {
  active: boolean;
  departments: readonly number[];
  role: "viewer" | "editor" | "approver" | "admin";
}

export interface OfficeAccessRecord {
  id: number;
  organizationId: number;
  ownerId: number;
  authorId: number;
  visibility: OfficeDocumentItem["visibility"];
  departmentId: number | null;
  trashed: boolean;
}

/** All operations must share the host transaction and its organization scope. */
export interface OfficeAccessTransaction {
  workspace: OfficeWorkspacePort;
  member(userId: number): Promise<OfficeMembership | null>;
  access(id: number): Promise<OfficeAccessRecord | null>;
  transfer(id: number, userId: number): Promise<void>;
  approve(id: number): Promise<void>;
  setTrashed(id: number, trashed: boolean): Promise<void>;
}

export type OfficeTransactionRunner = <T>(run: (tx: OfficeAccessTransaction) => Promise<T>) => Promise<T>;

const validId = (id: unknown) => Number.isSafeInteger(id) && Number(id) > 0;
function requireAccess(ok: unknown, status = 403): asserts ok {
  if (!ok) throw Object.assign(new Error(status === 404 ? "문서를 찾을 수 없습니다." : "문서 접근 권한이 없습니다."), {status});
}

function active(member: OfficeMembership | null, organization: number, user: number): member is OfficeMembership {
  return !!member && member.active === true && validId(user) && validId(organization) &&
    member.userId === user && member.organizationId === organization &&
    Array.isArray(member.departments) && ["viewer","editor","approver","admin"].includes(member.role);
}

function editor(member: OfficeMembership) {
  return member.role === "editor" || member.role === "admin";
}

function visible(member: OfficeMembership, doc: OfficeAccessRecord | null, id: number, trash = false): doc is OfficeAccessRecord {
  if (!doc || !validId(id) || doc.id !== id || doc.organizationId !== member.organizationId ||
      !validId(doc.ownerId) || !validId(doc.authorId) || doc.trashed !== trash) return false;
  if (trash && (!editor(member) || member.userId !== doc.ownerId)) return false;
  switch (doc.visibility) {
    case "PRIVATE": return doc.ownerId === member.userId;
    case "DEPARTMENT": return validId(doc.departmentId) && member.departments.includes(doc.departmentId!);
    case "OFFICIAL": return true;
    default: return false;
  }
}

function creation(member: OfficeMembership, visibility: string, department?: number | null) {
  requireAccess(editor(member));
  if (visibility === "DEPARTMENT") requireAccess(validId(department) && member.departments.includes(department!));
  else requireAccess((visibility === "PRIVATE" || visibility === "OFFICIAL") && department == null);
}

/** Bind once per authenticated session. A changed permission version requires a fresh session. */
export function createAuthorizedWorkspace(identity: OfficeSession | null, transaction: OfficeTransactionRunner) {
  const { organizationId, userId, permissionVersion, expiresAt } = identity ?? {organizationId:0,userId:0,permissionVersion:-1};
  function checkSession() {
    if (!identity || (expiresAt !== undefined && (!Number.isFinite(expiresAt) || Date.now() >= expiresAt)))
      throw Object.assign(new Error("로그인이 필요합니다."), {status:401});
  }
  async function run<T>(action: (tx: OfficeAccessTransaction, member: OfficeMembership) => Promise<T>) {
    checkSession();
    return transaction(async tx => {
      requireAccess(validId(userId) && validId(organizationId) && Number.isSafeInteger(permissionVersion) && permissionVersion >= 0);
      const member = await tx.member(userId);
      if (!active(member, organizationId, userId))
        throw Object.assign(new Error("사용 권한이 철회되었습니다."), {status:403, code:"PERMISSION_REVOKED"});
      if (member.permissionVersion !== permissionVersion)
        throw Object.assign(new Error("권한이 변경되었습니다. 다시 인증해 주세요."), {status:403, code:"PERMISSIONS_CHANGED"});
      checkSession();
      return action(tx, member);
    });
  }
  function withDocument<T>(id: number, action: (tx: OfficeAccessTransaction, member: OfficeMembership, doc: OfficeAccessRecord) => Promise<T>, trash = false) {
    return run(async (tx, member) => {
      requireAccess(validId(id), 404);
      const doc = await tx.access(id);
      requireAccess(visible(member, doc, id, trash), 404);
      checkSession();
      return action(tx, member, doc);
    });
  }
  const workspace: OfficeWorkspacePort = {
    listDocuments({scope, doc_type, q} = {}) {
      return run(async (tx, member) => {
        const { documents } = await tx.workspace.listDocuments({scope, doc_type, q});
        const result: OfficeDocumentItem[] = [];
        for (const item of documents) {
          const doc = await tx.access(item.id);
          if (visible(member, doc, item.id) && (scope !== "mine" || doc.authorId === userId)) result.push(item);
        }
        return {documents:result};
      });
    },
    getDocument(id) {
      return withDocument(id, async (tx, member) => {
        const detail = await tx.workspace.getDocument(id);
        return {...detail, can_edit: editor(member) && detail.can_edit === true};
      });
    },
    getDocumentBytes(id) {
      return withDocument(id, tx => tx.workspace.getDocumentBytes(id));
    },
    getOnlyOfficeConfig(id) {
      return withDocument(id, (tx, member) => {
        requireAccess(editor(member));
        return tx.workspace.getOnlyOfficeConfig(id);
      });
    },
    createDocument({title, doc_type, visibility, department_id, content}) {
      return run((tx, member) => {
        creation(member, visibility, department_id);
        return tx.workspace.createDocument({title, doc_type, visibility, department_id, content});
      });
    },
    uploadDocument({file, title, visibility = "PRIVATE", department_id}) {
      return run((tx, member) => {
        creation(member, visibility, department_id);
        return tx.workspace.uploadDocument({file, title, visibility, department_id});
      });
    },
    updateDocument(id, {title, content, is_starred, expected_etag, note}) {
      return withDocument(id, (tx, member) => {
        requireAccess(editor(member));
        return tx.workspace.updateDocument(id, {title, content, is_starred, expected_etag, note});
      });
    },
    saveDocumentBytes(id, bytes, {expectedEtag, expectedTitle, note} = {}) {
      return withDocument(id, (tx, member) => {
        requireAccess(editor(member));
        return tx.workspace.saveDocumentBytes(id, bytes, {expectedEtag, expectedTitle, note});
      });
    },
    deleteDocument(id) {
      return withDocument(id, async (tx, member, doc) => {
        requireAccess(editor(member) && doc.ownerId === userId);
        await tx.setTrashed(id, true);
        return {ok:true};
      });
    },
  };
  return {
    ...workspace,
    transferOwnership(id: number, nextOwner: number) {
      return withDocument(id, async (tx, member, doc) => {
        requireAccess(editor(member) && doc.ownerId === userId && validId(nextOwner) && nextOwner !== userId);
        const target = await tx.member(nextOwner);
        requireAccess(active(target, organizationId, nextOwner) && editor(target) &&
          visible(target, {...doc, ownerId:nextOwner}, id));
        checkSession();
        await tx.transfer(id, nextOwner);
      });
    },
    approveDocument(id: number) {
      return withDocument(id, (tx, member, doc) => {
        requireAccess((member.role === "approver" || member.role === "admin") &&
          userId !== doc.authorId && userId !== doc.ownerId);
        return tx.approve(id);
      });
    },
    listTrash() {
      return run(async (tx, member) => {
        requireAccess(editor(member));
        const {documents} = await tx.workspace.listDocuments({scope:"trash"});
        const result: OfficeDocumentItem[] = [];
        for (const item of documents) {
          if (visible(member, await tx.access(item.id), item.id, true)) result.push(item);
        }
        return {documents:result};
      });
    },
    restoreDocument(id: number) {
      return withDocument(id, tx => tx.setTrashed(id, false), true);
    },
    purgeDocument(id: number) {
      return withDocument(id, tx => tx.workspace.deleteDocument(id), true);
    },
  };
}
