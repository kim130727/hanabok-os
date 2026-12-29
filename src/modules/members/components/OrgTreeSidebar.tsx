import { useMemo, useState } from "react";
import {
  Check,
  ChevronDown,
  ChevronRight,
  FolderPlus,
  Pencil,
  Plus,
  Settings,
  Trash2,
  UserPlus,
  X,
} from "lucide-react";
import type { OrgTreeNode } from "../contracts/workspace";

export interface OrgTreeSidebarProps {
  nodes: OrgTreeNode[];
  totalMembers: number;
  unlinkedCount: number;
  activeNodeId: number | null;
  unclassifiedActive: boolean;
  canManage: boolean;
  selectedMemberIds: number[];
  onSelectAll: () => void;
  onSelectUnclassified: () => void;
  onSelectNode: (nodeId: number) => void;
  onCreateNodes?: (parentId: number | null, names: string[]) => Promise<void>;
  onRenameNode?: (nodeId: number, name: string) => Promise<void>;
  onDeleteNode?: (nodeId: number) => Promise<void>;
  onAssignSelected?: (nodeId: number) => Promise<void>;
}

export function collectDescendantMemberIds(nodes: OrgTreeNode[], rootId: number): Set<number> {
  const byParent = new Map<number | null, OrgTreeNode[]>();
  const byId = new Map<number, OrgTreeNode>();
  for (const n of nodes) {
    byId.set(n.id, n);
    const list = byParent.get(n.parent_id) ?? [];
    list.push(n);
    byParent.set(n.parent_id, list);
  }
  const result = new Set<number>();
  const walk = (id: number) => {
    const node = byId.get(id);
    if (!node) return;
    for (const mid of node.member_ids) result.add(mid);
    for (const child of byParent.get(id) ?? []) walk(child.id);
  };
  walk(rootId);
  return result;
}

export function OrgTreeSidebar({
  nodes,
  totalMembers,
  unlinkedCount,
  activeNodeId,
  unclassifiedActive,
  canManage,
  selectedMemberIds,
  onSelectAll,
  onSelectUnclassified,
  onSelectNode,
  onCreateNodes,
  onRenameNode,
  onDeleteNode,
  onAssignSelected,
}: OrgTreeSidebarProps) {
  const [manageMode, setManageMode] = useState(false);
  const [collapsed, setCollapsed] = useState<Record<number, boolean>>({});
  const [newRootName, setNewRootName] = useState("");
  const [addingUnderId, setAddingUnderId] = useState<number | null>(null);
  const [newChildNames, setNewChildNames] = useState("");
  const [renamingId, setRenamingId] = useState<number | null>(null);
  const [renameDraft, setRenameDraft] = useState("");
  const [busy, setBusy] = useState(false);

  const childrenByParent = useMemo(() => {
    const map = new Map<number | null, OrgTreeNode[]>();
    for (const n of nodes) {
      const list = map.get(n.parent_id) ?? [];
      list.push(n);
      map.set(n.parent_id, list);
    }
    return map;
  }, [nodes]);

  const countByNode = useMemo(() => {
    const counts = new Map<number, number>();
    for (const n of nodes) {
      counts.set(n.id, collectDescendantMemberIds(nodes, n.id).size);
    }
    return counts;
  }, [nodes]);

  async function handleAddRoot(e: React.FormEvent) {
    e.preventDefault();
    if (!onCreateNodes) return;
    const names = newRootName
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    if (names.length === 0) return;
    setBusy(true);
    try {
      await onCreateNodes(null, names);
      setNewRootName("");
    } finally {
      setBusy(false);
    }
  }

  async function handleAddChildren(parentId: number) {
    if (!onCreateNodes) return;
    const names = newChildNames
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    if (names.length === 0) return;
    setBusy(true);
    try {
      await onCreateNodes(parentId, names);
      setNewChildNames("");
      setAddingUnderId(null);
      setCollapsed((prev) => ({ ...prev, [parentId]: false }));
    } finally {
      setBusy(false);
    }
  }

  async function handleRenameSubmit(nodeId: number) {
    if (!onRenameNode) return;
    const trimmed = renameDraft.trim();
    if (!trimmed) return;
    setBusy(true);
    try {
      await onRenameNode(nodeId, trimmed);
      setRenamingId(null);
    } finally {
      setBusy(false);
    }
  }

  async function handleDelete(node: OrgTreeNode) {
    if (!onDeleteNode) return;
    setBusy(true);
    try {
      await onDeleteNode(node.id);
    } finally {
      setBusy(false);
    }
  }

  function renderNode(node: OrgTreeNode, depth: number) {
    const children = childrenByParent.get(node.id) ?? [];
    const isCollapsed = Boolean(collapsed[node.id]);
    const isActive = activeNodeId === node.id;
    const isRenaming = renamingId === node.id;
    const isAddingChild = addingUnderId === node.id;
    const count = countByNode.get(node.id) ?? 0;

    return (
      <div key={node.id} className="space-y-0.5">
        <div
          style={{ paddingLeft: `${depth * 14 + 6}px` }}
          className={`group flex items-center gap-1.5 pr-2 py-1.5 rounded-md transition-colors ${
            isActive
              ? "bg-indigo-50 text-[#0D386E] font-semibold"
              : "text-slate-700 hover:bg-slate-100"
          }`}
        >
          {children.length > 0 ? (
            <button
              type="button"
              onClick={() => setCollapsed((prev) => ({ ...prev, [node.id]: !isCollapsed }))}
              aria-label={isCollapsed ? "펼치기" : "접기"}
              className="p-0.5 text-slate-400 hover:text-slate-700 shrink-0"
            >
              {isCollapsed ? (
                <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
              )}
            </button>
          ) : (
            <span className="w-4 shrink-0" aria-hidden="true" />
          )}

          {isRenaming ? (
            <div className="flex-1 flex items-center gap-1 min-w-0">
              <input
                autoFocus
                value={renameDraft}
                onChange={(e) => setRenameDraft(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    void handleRenameSubmit(node.id);
                  } else if (e.key === "Escape") {
                    setRenamingId(null);
                  }
                }}
                className="flex-1 min-w-0 px-2 py-1 rounded border border-[#1A75D2] bg-white text-sm text-slate-900"
              />
              <button
                type="button"
                disabled={busy}
                onClick={() => void handleRenameSubmit(node.id)}
                aria-label="이름 저장"
                className="p-1 rounded bg-[#1A75D2] text-white"
              >
                <Check className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => setRenamingId(null)}
                aria-label="취소"
                className="p-1 rounded text-slate-500 hover:bg-slate-200"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          ) : (
            <>
              <button
                type="button"
                onClick={() => onSelectNode(node.id)}
                className={`flex-1 min-w-0 text-left truncate ${depth === 0 ? "font-bold" : ""}`}
              >
                {node.name}
              </button>
              <span className="text-xs text-slate-400 tabular-nums shrink-0">({count})</span>

              {canManage && selectedMemberIds.length > 0 && onAssignSelected && !manageMode && (
                <button
                  type="button"
                  disabled={busy}
                  onClick={() => void onAssignSelected(node.id)}
                  title={`선택한 ${selectedMemberIds.length}명을 '${node.name}'에 배정`}
                  className="p-1 rounded bg-[#1A75D2] text-white hover:bg-[#145CA8] shrink-0"
                >
                  <UserPlus className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              )}

              {canManage && manageMode && (
                <div className="inline-flex items-center gap-0.5 shrink-0">
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => {
                      setRenamingId(node.id);
                      setRenameDraft(node.name);
                      setAddingUnderId(null);
                    }}
                    title="이름 변경"
                    aria-label={`${node.name} 이름 변경`}
                    className="p-1 rounded text-slate-500 hover:bg-slate-200 hover:text-[#0D386E]"
                  >
                    <Pencil className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => {
                      setAddingUnderId(isAddingChild ? null : node.id);
                      setNewChildNames("");
                      setRenamingId(null);
                    }}
                    title="하위트리 추가 (쉼표로 여러 개 입력 가능)"
                    aria-label={`${node.name} 하위트리 추가`}
                    className="p-1 rounded text-slate-500 hover:bg-slate-200 hover:text-[#1A75D2]"
                  >
                    <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => void handleDelete(node)}
                    title="삭제"
                    aria-label={`${node.name} 삭제`}
                    className="p-1 rounded text-slate-400 hover:bg-rose-100 hover:text-rose-700"
                  >
                    <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                </div>
              )}
            </>
          )}
        </div>

        {isAddingChild && (
          <div style={{ paddingLeft: `${(depth + 1) * 14 + 10}px` }} className="pr-2 py-1">
            <div className="flex items-center gap-1">
              <input
                autoFocus
                value={newChildNames}
                onChange={(e) => setNewChildNames(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    void handleAddChildren(node.id);
                  } else if (e.key === "Escape") {
                    setAddingUnderId(null);
                  }
                }}
                placeholder="1목장, 2목장..."
                className="flex-1 min-w-0 px-2.5 py-1.5 rounded border border-[#1A75D2] bg-white text-xs"
              />
              <button
                type="button"
                disabled={busy}
                onClick={() => void handleAddChildren(node.id)}
                className="px-2.5 py-1.5 rounded bg-[#1A75D2] text-white text-xs font-semibold shrink-0"
              >
                추가
              </button>
            </div>
          </div>
        )}

        {!isCollapsed && children.length > 0 && (
          <div className="space-y-0.5">{children.map((child) => renderNode(child, depth + 1))}</div>
        )}
      </div>
    );
  }

  const rootNodes = childrenByParent.get(null) ?? [];

  return (
    <aside
      aria-label="조직 트리"
      className="md:w-72 bg-slate-50/70 border-b md:border-b-0 md:border-r border-slate-200 flex flex-col shrink-0 text-sm"
    >
      <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-white">
        <span className="font-bold text-slate-800 text-base">2026</span>
        {canManage && onCreateNodes && (
          <button
            type="button"
            onClick={() => {
              setManageMode((v) => !v);
              setRenamingId(null);
              setAddingUnderId(null);
            }}
            className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md text-xs font-semibold transition-colors ${
              manageMode
                ? "bg-[#1A75D2] text-white"
                : "text-slate-600 hover:bg-slate-100"
            }`}
          >
            <Settings className="w-3.5 h-3.5" aria-hidden="true" />
            {manageMode ? "편집완료" : "관리"}
          </button>
        )}
      </div>

      {manageMode && canManage && onCreateNodes && (
        <form onSubmit={(e) => void handleAddRoot(e)} className="p-2.5 border-b border-slate-200 bg-indigo-50/50 space-y-1.5">
          <div className="flex items-center gap-1.5">
            <input
              value={newRootName}
              onChange={(e) => setNewRootName(e.target.value)}
              placeholder="상위트리 추가 (예: 목장)"
              className="flex-1 min-w-0 px-2.5 py-1.5 rounded border border-slate-300 bg-white text-xs"
            />
            <button
              type="submit"
              disabled={busy || !newRootName.trim()}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded bg-[#0D386E] text-white text-xs font-semibold disabled:opacity-50 shrink-0"
            >
              <FolderPlus className="w-3.5 h-3.5" aria-hidden="true" />
              추가
            </button>
          </div>
          <div className="text-[11px] text-slate-500">
            쉼표(,)로 여러 개 동시 추가 · ✎/+/🗑로 편집
          </div>
        </form>
      )}

      <div className="p-2.5 space-y-1 overflow-y-auto flex-1">
        <button
          type="button"
          onClick={onSelectAll}
          className={`w-full text-left px-2.5 py-2 rounded-md font-semibold flex items-center justify-between ${
            activeNodeId === null && !unclassifiedActive
              ? "bg-indigo-50 text-[#0D386E]"
              : "text-slate-700 hover:bg-slate-100"
          }`}
        >
          <span>전체</span>
          <span className="text-slate-500 tabular-nums text-xs">({totalMembers})</span>
        </button>

        <div className="pt-1 space-y-1">
          {rootNodes.map((root) => renderNode(root, 0))}
        </div>

        <div className="pt-2.5 mt-2.5 border-t border-slate-200">
          <button
            type="button"
            onClick={onSelectUnclassified}
            className={`w-full text-left px-2.5 py-1.5 rounded-md flex items-center justify-between ${
              unclassifiedActive
                ? "bg-indigo-50 text-[#0D386E] font-semibold"
                : "text-slate-600 hover:bg-slate-100"
            }`}
          >
            <span>미연결/새가족</span>
            <span className="text-slate-400 tabular-nums text-xs">({unlinkedCount})</span>
          </button>
        </div>
      </div>
    </aside>
  );
}
