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
import {
  decryptLocalWorkspace,
  encryptLocalWorkspace,
  isEncryptedHanabokFile,
} from "./localCrypto";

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
  department_id?: number;
  budget_version_id?: number;
  lines?: {budget_line_id?: number;amount:number}[];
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
    paymentReferences?: string[];
  };
  approvals: AdminApprovalItem[];
  officeDocs: LocalOfficeDocRecord[];
}

const LEGACY_STORAGE_KEY = "hanabok.local.workspace.v1";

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
          "<h1>주간 사역 계획서</h1><p>하나복 OS 무료 로컬 모드에서 작성된 문서입니다. 편집기에서 .docx, .xlsx, .pptx, .hwpx로 직접 열고 저장할 수 있습니다.</p>",
        version: 1,
        is_starred: true,
        created_at: now,
        updated_at: now,
      },
    ],
  };
}

// 공용 PC 보안을 위해 평문 localStorage를 사용하지 않고 메모리에서만 보관합니다.
let cachedWorkspace: LocalWorkspaceData | null = null;
let currentFileHandle: FileSystemFileHandle | null = null;
let currentFileName: string | null = null;
let activeRecoveryKey: string | null = null;
let hasUnsavedChanges = false;
const listeners = new Set<() => void>();

function purgeLegacyPlaintextStorage(): void {
  if (typeof window !== "undefined") {
    try {
      window.localStorage.removeItem(LEGACY_STORAGE_KEY);
    } catch {
      // ignore
    }
  }
}

function notifyListeners(): void {
  for (const fn of listeners) fn();
}

export function subscribeLocalWorkspace(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export function getLocalFileState(): {
  fileName: string | null;
  dirty: boolean;
  hasRecoveryKey: boolean;
} {
  return {
    fileName: currentFileName,
    dirty: hasUnsavedChanges,
    hasRecoveryKey: Boolean(activeRecoveryKey),
  };
}

export function loadLocalWorkspace(): LocalWorkspaceData {
  purgeLegacyPlaintextStorage();
  if (!cachedWorkspace) {
    cachedWorkspace = createDefaultLocalWorkspace();
  }
  return cachedWorkspace;
}

export function updateLocalWorkspace(
  updater: (draft: LocalWorkspaceData) => void,
): LocalWorkspaceData {
  const current = loadLocalWorkspace();
  updater(current);
  current.savedAt = new Date().toISOString();
  hasUnsavedChanges = true;
  notifyListeners();
  return current;
}

export function parseLocalWorkspaceJson(raw: string): LocalWorkspaceData {
  const parsed = JSON.parse(raw) as Partial<LocalWorkspaceData>;
  if (!parsed || typeof parsed !== "object" || parsed.format !== "hanabok-local-workspace") {
    throw new Error("올바른 하나복 로컬 업무 데이터 파일이 아닙니다.");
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
      paymentReferences: Array.isArray(parsed.erp?.paymentReferences) ? parsed.erp.paymentReferences : [],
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
  return JSON.stringify(target);
}

export function resetLocalWorkspace(): LocalWorkspaceData {
  purgeLegacyPlaintextStorage();
  currentFileHandle = null;
  currentFileName = null;
  activeRecoveryKey = null;
  hasUnsavedChanges = false;
  cachedWorkspace = createDefaultLocalWorkspace();
  notifyListeners();
  return cachedWorkspace;
}

interface PickerWindow extends Window {
  showOpenFilePicker?: (opts?: unknown) => Promise<FileSystemFileHandle[]>;
  showSaveFilePicker?: (opts?: unknown) => Promise<FileSystemFileHandle>;
}

export type PickedLocalFileResult =
  | { status: "loaded"; fileName: string; data: LocalWorkspaceData }
  | { status: "needs-password"; fileName: string; rawText: string; handle: FileSystemFileHandle | null };

/**
 * 내 PC에서 `.hanabok`(암호화) 또는 구 `.hanabok.json` 파일을 선택합니다.
 * 암호화된 파일이면 비밀번호/복구 키 입력 단계로 넘깁니다.
 */
export async function pickLocalWorkspaceFile(file?: File): Promise<PickedLocalFileResult> {
  let rawText = "";
  let fileName = "workspace.hanabok";
  let handle: FileSystemFileHandle | null = null;

  if (file) {
    rawText = await file.text();
    fileName = file.name;
  } else {
    const win = window as PickerWindow;
    if (!win.showOpenFilePicker) {
      throw new Error("FILE_INPUT_FALLBACK");
    }
    const [pickedHandle] = await win.showOpenFilePicker({
      multiple: false,
      types: [
        {
          description: "하나복 암호화 업무 파일 (.hanabok, .json)",
          accept: { "application/octet-stream": [".hanabok"], "application/json": [".json"] },
        },
      ],
    });
    const picked = await pickedHandle.getFile();
    rawText = await picked.text();
    fileName = picked.name;
    handle = pickedHandle;
  }

  if (isEncryptedHanabokFile(rawText)) {
    return { status: "needs-password", fileName, rawText, handle };
  }

  // 기존 평문 .hanabok.json 호환 열기
  const parsed = parseLocalWorkspaceJson(rawText);
  cachedWorkspace = parsed;
  currentFileHandle = null; // 평문 파일은 다음 저장 시 암호화(.hanabok)로 새 저장 유도
  currentFileName = fileName;
  activeRecoveryKey = null;
  hasUnsavedChanges = true;
  notifyListeners();
  return { status: "loaded", fileName, data: parsed };
}

/**
 * 비밀번호 또는 복구 키로 `.hanabok` 암호화 파일을 복호화해 메모리에 로드합니다.
 */
export async function unlockEncryptedLocalFile(
  rawText: string,
  fileName: string,
  secret: string,
  handle: FileSystemFileHandle | null = null,
): Promise<{ fileName: string; unlockedBy: "password" | "recovery"; data: LocalWorkspaceData }> {
  const { plaintextJson, unlockedBy } = await decryptLocalWorkspace(rawText, secret);
  const parsed = parseLocalWorkspaceJson(plaintextJson);
  cachedWorkspace = parsed;
  currentFileHandle = handle;
  currentFileName = fileName;
  activeRecoveryKey = unlockedBy === "recovery" ? secret.trim().toUpperCase() : null;
  hasUnsavedChanges = false;
  notifyListeners();
  return { fileName, unlockedBy, data: parsed };
}

/**
 * 현재 로컬 업무 데이터를 AES-256-GCM으로 암호화해 `.hanabok` 파일로 저장합니다.
 * 복구 키(HBK-...)도 함께 생성·래핑되어 비밀번호 분실 시 자체 복구가 가능합니다.
 */
export async function saveEncryptedWorkspaceToFile(
  password: string,
  saveAs = false,
): Promise<{ fileName: string; recoveryKey: string; isNewRecoveryKey: boolean }> {
  const plaintext = serializeLocalWorkspace();
  const isNewRecoveryKey = !activeRecoveryKey;
  const { envelopeJson, recoveryKey } = await encryptLocalWorkspace(plaintext, password, {
    recoveryKey: activeRecoveryKey ?? undefined,
  });

  const defaultName =
    currentFileName && currentFileName.endsWith(".hanabok")
      ? currentFileName
      : `hanabok-local-${new Date().toISOString().slice(0, 10)}.hanabok`;

  const win = window as PickerWindow;
  let savedName = defaultName;

  if (win.showSaveFilePicker) {
    let handle = saveAs ? null : currentFileHandle;
    if (!handle || !currentFileName?.endsWith(".hanabok")) {
      handle = await win.showSaveFilePicker({
        suggestedName: defaultName,
        types: [
          {
            description: "하나복 암호화 업무 파일 (.hanabok)",
            accept: { "application/octet-stream": [".hanabok"] },
          },
        ],
      });
      currentFileHandle = handle;
    }
    const writable = await handle.createWritable();
    await writable.write(envelopeJson);
    await writable.close();
    savedName = handle.name;
  } else {
    const blob = new Blob([envelopeJson], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = defaultName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  currentFileName = savedName;
  activeRecoveryKey = recoveryKey;
  hasUnsavedChanges = false;
  notifyListeners();
  return { fileName: savedName, recoveryKey, isNewRecoveryKey };
}

/** 테스트 전용: 메모리 캐시 초기화 */
export function __resetLocalWorkspaceForTests(): void {
  cachedWorkspace = null;
  currentFileHandle = null;
  currentFileName = null;
  activeRecoveryKey = null;
  hasUnsavedChanges = false;
}

const workspaceOwners = new WeakMap<LocalWorkspaceData, string>();
export function assertLocalChurch(id: string) {
  const ws = loadLocalWorkspace();
  if (!id || (workspaceOwners.has(ws) && workspaceOwners.get(ws) !== id)) {
    throw new Error("다른 교회의 로컬 작업 공간입니다.");
  }
  workspaceOwners.set(ws, id);
}
