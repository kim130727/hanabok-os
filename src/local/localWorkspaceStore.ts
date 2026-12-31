import type { AdminApprovalItem } from "../admin/api";
import type { Payable } from "../modules/contracts/v1/ports";
import type {
  AttendanceSessionItem,
  ChurchGroupItem,
  HouseholdItem,
  MemberDetail,
  OrgTreeNode,
  PastoralCareItem,
} from "../modules/members/contracts/workspace";

export interface LocalBudgetLine {
  id: number;
  department_id: number;
  item_id: number;
  item_code: string;
  item_name: string;
  direction: "EXPENSE";
  category_name: string;
  department_name: string;
  amount: number;
  approved_amount: number;
  reserved_amount: number;
  executed_amount: number;
  available_amount: number;
  basis_note: string;
}

export interface LocalExpenseItem {
  id: number;
  fiscal_year: number;
  title: string;
  total_amount: number;
  paid_amount: number;
  remaining_amount: number;
  status: string;
  status_label: string;
  approval_document_id: number | null;
  approval_status: string | null;
  can_view_document: boolean;
}

export interface LocalOfficeDocRecord {
  id: number;
  title: string;
  doc_type: string;
  visibility: "PRIVATE" | "DEPARTMENT" | "OFFICIAL";
  textContent: string;
  version: number;
  is_starred: boolean;
  created_at: string;
  updated_at: string;
}

export interface LocalWorkspaceData {
  format: "hanabok-local-workspace";
  schemaVersion: 1;
  savedAt: string;
  workspaceName: string;
  members: {
    items: MemberDetail[];
    attendance: AttendanceSessionItem[];
    pastoral: PastoralCareItem[];
    households: HouseholdItem[];
    groups: ChurchGroupItem[];
    orgNodes: OrgTreeNode[];
  };
  erp: {
    budgetLines: LocalBudgetLine[];
    expenses: LocalExpenseItem[];
    payables: Payable[];
  };
  approvals: AdminApprovalItem[];
  officeDocs: LocalOfficeDocRecord[];
}

const STORAGE_KEY = "hanabok.local.workspace.v1";

export function createDefaultLocalWorkspace(workspaceName = "내 로컬 교회"): LocalWorkspaceData {
  const year = new Date().getFullYear();
  const now = new Date().toISOString();
  return {
    format: "hanabok-local-workspace",
    schemaVersion: 1,
    savedAt: now,
    workspaceName,
    members: {
      items: [
        {
          id: 1,
          member_no: "LOCAL-001",
          user_id: null,
          name: "김은혜",
          status: "ACTIVE",
          status_label: "등록교인",
          position: "집사",
          gender: "F",
          birth_date: "1986-04-12",
          phone: "010-1234-5678",
          email: "grace@example.org",
          address: "서울시 송파구",
          is_minor: false,
          registered_at: "2021-03-07",
          note: "찬양팀 봉사",
          households: [],
          groups: [],
          departments: [],
          histories: [],
          educations: [],
        },
      ],
      attendance: [],
      pastoral: [],
      households: [],
      groups: [],
      orgNodes: [],
    },
    erp: {
      budgetLines: [
        {
          id: 1,
          department_id: 1,
          item_id: 101,
          item_code: "EDU-01",
          item_name: "교육부 교재비",
          direction: "EXPENSE",
          category_name: "교육사역",
          department_name: "교육부",
          amount: 1000000,
          approved_amount: 1000000,
          reserved_amount: 300000,
          executed_amount: 200000,
          available_amount: 500000,
          basis_note: "주일학교 교재 및 활동비",
        },
        {
          id: 2,
          department_id: 2,
          item_id: 201,
          item_code: "WOR-01",
          item_name: "예배부 음향·방송 유지비",
          direction: "EXPENSE",
          category_name: "예배사역",
          department_name: "예배부",
          amount: 1500000,
          approved_amount: 1500000,
          reserved_amount: 0,
          executed_amount: 450000,
          available_amount: 1050000,
          basis_note: "예배 방송 장비 관리",
        },
      ],
      expenses: [
        {
          id: 501,
          fiscal_year: year,
          title: "교육부 상반기 교재 구입",
          total_amount: 300000,
          paid_amount: 100000,
          remaining_amount: 200000,
          status: "PARTIALLY_PAID",
          status_label: "부분 지급",
          approval_document_id: 9001,
          approval_status: "APPROVED",
          can_view_document: true,
        },
      ],
      payables: [
        {
          id: 501,
          title: "교육부 상반기 교재 구입",
          department_name: "교육부",
          approval_document_id: 9001,
          status: "PARTIALLY_PAID",
          total_amount: 300000,
          paid_amount: 100000,
          remaining_amount: 200000,
        },
      ],
    },
    approvals: [
      {
        id: "apr-local-1",
        churchId: "local",
        title: "교육부 주일학교 간식 및 교재 구입",
        docType: "EXPENSE",
        departmentId: "education",
        amount: 150000,
        description: "주일학교 분반 교재 및 간식 비용 지출결의",
        requesterUid: "local-user",
        policyId: "local-pol-1",
        policyVersion: 1,
        status: "IN_PROGRESS",
        currentStepIndex: 0,
        steps: [{ stepOrder: 1, approverUid: "local-approver", status: "PENDING" }],
        erpPaymentExpenseId: null,
      },
    ],
    officeDocs: [
      {
        id: 1001,
        title: "주간 사역 계획서 (로컬 문서)",
        doc_type: "HTML",
        visibility: "OFFICIAL",
        textContent:
          "<h1>주간 사역 계획서</h1><p>하나복 OS 무료 로컬 모드에서 작성된 문서입니다. 상단의 <strong>PC에 저장</strong> 버튼으로 모든 데이터를 내 PC 파일로 보관할 수 있습니다.</p>",
        version: 1,
        is_starred: true,
        created_at: now,
        updated_at: now,
      },
    ],
  };
}

let cachedWorkspace: LocalWorkspaceData | null = null;
let currentFileHandle: FileSystemFileHandle | null = null;
let currentFileName: string | null = null;
const listeners = new Set<() => void>();

function notifyListeners(): void {
  for (const fn of listeners) fn();
}

export function subscribeLocalWorkspace(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function getLocalFileName(): string | null {
  return currentFileName;
}

export function loadLocalWorkspace(): LocalWorkspaceData {
  if (cachedWorkspace) return cachedWorkspace;
  if (typeof window !== "undefined") {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = parseLocalWorkspaceJson(raw);
        cachedWorkspace = parsed;
        return parsed;
      }
    } catch {
      // 손상된 로컬 스토리지는 기본값으로 초기화
    }
  }
  cachedWorkspace = createDefaultLocalWorkspace();
  return cachedWorkspace;
}

export function saveLocalWorkspaceToBrowser(data: LocalWorkspaceData): void {
  data.savedAt = new Date().toISOString();
  cachedWorkspace = data;
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    } catch {
      // 용량 초과 시 메모리 상태는 유지
    }
  }
  notifyListeners();
}

export function updateLocalWorkspace(
  updater: (draft: LocalWorkspaceData) => void,
): LocalWorkspaceData {
  const current = loadLocalWorkspace();
  updater(current);
  saveLocalWorkspaceToBrowser(current);
  return current;
}

export function parseLocalWorkspaceJson(raw: string): LocalWorkspaceData {
  const parsed = JSON.parse(raw) as Partial<LocalWorkspaceData>;
  if (!parsed || typeof parsed !== "object" || parsed.format !== "hanabok-local-workspace") {
    throw new Error("올바른 하나복 로컬 파일(.hanabok.json)이 아닙니다.");
  }
  const fallback = createDefaultLocalWorkspace(
    typeof parsed.workspaceName === "string" && parsed.workspaceName.trim()
      ? parsed.workspaceName.trim()
      : "내 로컬 교회",
  );
  return {
    format: "hanabok-local-workspace",
    schemaVersion: 1,
    savedAt: typeof parsed.savedAt === "string" ? parsed.savedAt : new Date().toISOString(),
    workspaceName: fallback.workspaceName,
    members: {
      items: Array.isArray(parsed.members?.items) ? parsed.members.items : [],
      attendance: Array.isArray(parsed.members?.attendance) ? parsed.members.attendance : [],
      pastoral: Array.isArray(parsed.members?.pastoral) ? parsed.members.pastoral : [],
      households: Array.isArray(parsed.members?.households) ? parsed.members.households : [],
      groups: Array.isArray(parsed.members?.groups) ? parsed.members.groups : [],
      orgNodes: Array.isArray(parsed.members?.orgNodes) ? parsed.members.orgNodes : [],
    },
    erp: {
      budgetLines: Array.isArray(parsed.erp?.budgetLines) ? parsed.erp.budgetLines : [],
      expenses: Array.isArray(parsed.erp?.expenses) ? parsed.erp.expenses : [],
      payables: Array.isArray(parsed.erp?.payables) ? parsed.erp.payables : [],
    },
    approvals: Array.isArray(parsed.approvals) ? parsed.approvals : [],
    officeDocs: Array.isArray(parsed.officeDocs) ? parsed.officeDocs : [],
  };
}

export function serializeLocalWorkspace(data?: LocalWorkspaceData): string {
  const target = data ?? loadLocalWorkspace();
  target.savedAt = new Date().toISOString();
  return JSON.stringify(target, null, 2);
}

export function resetLocalWorkspace(): LocalWorkspaceData {
  currentFileHandle = null;
  currentFileName = null;
  const fresh = createDefaultLocalWorkspace();
  saveLocalWorkspaceToBrowser(fresh);
  return fresh;
}

interface PickerWindow extends Window {
  showOpenFilePicker?: (opts?: unknown) => Promise<FileSystemFileHandle[]>;
  showSaveFilePicker?: (opts?: unknown) => Promise<FileSystemFileHandle>;
}

/**
 * 내 PC에서 `.hanabok.json` 파일을 열어 로컬 워크스페이스 전체(Office·전자결재·ERP·Members)를 불러옵니다.
 */
export async function openLocalWorkspaceFile(file?: File): Promise<{ fileName: string; data: LocalWorkspaceData }> {
  let text = "";
  let fileName = "workspace.hanabok.json";

  if (file) {
    text = await file.text();
    fileName = file.name;
    currentFileHandle = null;
  } else {
    const win = window as PickerWindow;
    if (!win.showOpenFilePicker) {
      throw new Error("FILE_INPUT_FALLBACK");
    }
    const [handle] = await win.showOpenFilePicker({
      multiple: false,
      types: [
        {
          description: "하나복 로컬 워크스페이스 (.hanabok.json)",
          accept: { "application/json": [".json"] },
        },
      ],
    });
    const picked = await handle.getFile();
    text = await picked.text();
    fileName = picked.name;
    currentFileHandle = handle;
  }

  const parsed = parseLocalWorkspaceJson(text);
  currentFileName = fileName;
  saveLocalWorkspaceToBrowser(parsed);
  return { fileName, data: parsed };
}

/**
 * 현재 로컬 워크스페이스(Office·전자결재·ERP·Members)를 내 PC 파일(`.hanabok.json`)로 저장합니다.
 */
export async function saveLocalWorkspaceToFile(saveAs = false): Promise<{ fileName: string }> {
  const json = serializeLocalWorkspace();
  const win = window as PickerWindow;

  if (win.showSaveFilePicker) {
    let handle = saveAs ? null : currentFileHandle;
    if (!handle) {
      handle = await win.showSaveFilePicker({
        suggestedName: currentFileName ?? `hanabok-local-${new Date().toISOString().slice(0, 10)}.hanabok.json`,
        types: [
          {
            description: "하나복 로컬 워크스페이스 (.hanabok.json)",
            accept: { "application/json": [".json"] },
          },
        ],
      });
      currentFileHandle = handle;
    }
    const writable = await handle.createWritable();
    await writable.write(json);
    await writable.close();
    currentFileName = handle.name;
    notifyListeners();
    return { fileName: handle.name };
  }

  // File System Access API 미지원 브라우저는 파일 다운로드로 폴백
  const fileName = currentFileName ?? `hanabok-local-${new Date().toISOString().slice(0, 10)}.hanabok.json`;
  const blob = new Blob([json], { type: "application/json;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  currentFileName = fileName;
  notifyListeners();
  return { fileName };
}

/** 테스트 전용: 메모리 캐시 초기화 */
export function __resetLocalWorkspaceForTests(): void {
  cachedWorkspace = null;
  currentFileHandle = null;
  currentFileName = null;
}
