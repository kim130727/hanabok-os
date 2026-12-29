import type { OfficeDocumentItem } from "../../types/office";

export interface FolderNode { id: string; parent: string; name: string }
export interface LibraryState {
  folders: FolderNode[];
  sequence: number;
  assigned: Record<number, string>;
  trash: Record<number, string>;
  recent: Record<number, string | null>;
  tags: Record<number, string[]>;
  history: {at: string; action: string; ids: number[]; detail: string}[];
}

export function initialLibrary(names: string[], assignments: Record<string,string>, trash: Record<string,{trashedAt:string}>): LibraryState {
  const folders = [...new Set(names)].map((name,i) => ({id:"f"+(i+1), parent:"", name}));
  const assigned: Record<number,string> = {};
  for (const [id,name] of Object.entries(assignments)) {
    const folder = folders.find(f => f.name === name);
    if (folder) assigned[Number(id)] = folder.id;
  }
  return {folders, assigned, sequence:folders.length, recent:{}, tags:{}, history:[],
    trash:Object.fromEntries(Object.entries(trash).map(([id,t])=>[id,t.trashedAt]))};
}

export function folderPath(folders: FolderNode[], id: string) {
  const parts: string[] = [];
  const visited = new Set<string>();
  while (id) {
    const item = folders.find(f => f.id === id);
    if (!item || visited.has(id)) throw new Error("폴더 경로를 확인할 수 없습니다.");
    visited.add(id);
    parts.unshift(item.name);
    id = item.parent;
  }
  return parts.join(" / ");
}

function logged(state: LibraryState, action: string, detail: string, ids: number[] = []): LibraryState {
  const entry = {action, detail, ids, at:new Date().toISOString()};
  return {...state, history:[entry,...state.history].slice(0,50)};
}

export function editFolder(state: LibraryState, id: string, name: string, parent: string) {
  name = name.normalize("NFC").trim();
  if (!name || name.length > 64 || /[\\/]/.test(name)) throw new Error("폴더 이름은 경로 구분자 없이 1~64자로 입력하세요.");
  const before = folderPath(state.folders,id);
  if (state.folders.some(f => f.id !== id && f.parent === parent && f.name.normalize("NFC") === name))
    throw new Error("같은 위치에 같은 이름의 폴더가 있습니다.");
  const sequence = state.sequence + (id ? 0 : 1);
  const node = {id:id || "f"+sequence, name, parent};
  const folders = id ? state.folders.map(f=>f.id===id ? node : f) : [...state.folders,node];
  let after: string;
  try { after = folderPath(folders,node.id); }
  catch { throw new Error("자기 자신이나 하위 폴더로 이동할 수 없습니다."); }
  return logged({...state, sequence, folders}, id ? "폴더 변경" : "폴더 생성", before ? before+" → "+after : after);
}

export function removeFolder(state: LibraryState, id: string) {
  const path = folderPath(state.folders,id);
  if (!id || state.folders.some(f => f.parent === id)) throw new Error("하위 폴더를 먼저 이동하거나 삭제하세요.");
  const assigned = {...state.assigned};
  const ids = Object.keys(assigned).map(Number).filter(key=>assigned[key]===id);
  for (const key of ids) delete assigned[key];
  return logged({...state, assigned, folders:state.folders.filter(f=>f.id!==id)}, "폴더 삭제",path,ids);
}

export type FileOperation = "move" | "trash" | "restore" | "purge" | "forget" | "tag";
const actions = {move:"폴더 이동",trash:"휴지통 이동",restore:"복원",purge:"영구 삭제",forget:"최근 목록 제거",tag:"태그 변경"};

export function changeFiles(state: LibraryState, op: FileOperation, targets: number[], value = "") {
  const ids = [...new Set(targets)];
  if (!ids.length) return state;
  const next = {...state, assigned:{...state.assigned}, trash:{...state.trash}, recent:{...state.recent}, tags:{...state.tags}};
  let detail = "";
  if (op === "move") detail = folderPath(state.folders,value) || "미분류";
  const tags = [...new Set(value.split(",").map(t=>t.trim().normalize("NFC")).filter(Boolean))];
  if (op === "tag") {
    if (tags.length > 12 || tags.some(t=>t.length>30)) throw new Error("태그는 30자 이내로 최대 12개까지 입력하세요.");
    detail = tags.join(", ") || "모두 제거";
  }
  const at = new Date().toISOString();
  for (const id of ids) {
    switch (op) {
      case "move": if (value) next.assigned[id]=value; else delete next.assigned[id]; break;
      case "trash": next.trash[id]=at; break;
      case "restore": delete next.trash[id]; break;
      case "forget": next.recent[id]=null; break;
      case "tag": if (tags.length) next.tags[id]=tags; else delete next.tags[id]; break;
      case "purge":
        delete next.assigned[id]; delete next.trash[id]; delete next.recent[id]; delete next.tags[id];
    }
  }
  return logged(next,actions[op],detail,ids);
}

export function recentDocuments(state: LibraryState, documents: OfficeDocumentItem[]) {
  const time = (d:OfficeDocumentItem) => state.recent[d.id] ?? d.last_opened_at ?? d.updated_at;
  return documents.filter(d=>state.recent[d.id]!==null).sort((a,b)=>time(b).localeCompare(time(a))).slice(0,10);
}

export async function applyToFiles(ids: number[], apply: (id:number)=>Promise<void>) {
  const succeeded: number[] = [], failed: number[] = [];
  for (const id of new Set(ids)) {
    try { await apply(id); succeeded.push(id); }
    catch { failed.push(id); }
  }
  return {succeeded,failed};
}
