export type StorageProviderKind = "b2" | "r2" | "local";

export type HanabokModuleId = "office" | "approvals" | "erp" | "members";

export type TenantMode = "unified" | "standalone";

export type ChurchRole =
  | "CHURCH_ADMIN"
  | "PASTOR"
  | "MINISTER"
  | "FINANCE"
  | "MEMBER";

export interface ChurchRoleAssignment {
  roleId: string;
  departmentId: string | null;
}

export interface ChurchFirebaseConfig {
  apiKey: string;
  authDomain: string;
  projectId: string;
  appId: string;
  storageBucket?: string;
  messagingSenderId?: string;
}

export interface ChurchTenantConfig {
  /** URL 및 저장소 격리에 사용하는 영문 소문자 슬러그 (예: saenuree3) */
  id: string;
  /** 교회 표시 이름 (예: 새누리3교회) */
  name: string;
  /** 부제 또는 지역 (예: 서울) */
  subtitle?: string;
  /** 독립 운영되는 교회 공개 홈페이지 URL */
  homepageUrl?: string;
  /** 교회 브랜드 강조 색상 */
  accentColor?: string;
  /** 연결된 비공개 파일 저장소 유형 */
  storageProvider: StorageProviderKind;
  /**
   * 통합형("unified") 또는 독립형("standalone") 운영 모드.
   * 통합형에서는 공용 Firebase 인스턴스를 공유하고 `churches/{churchId}/...` 경로를 강제합니다.
   */
  mode?: TenantMode;
  /** 교회 운영 상태 */
  status?: "initializing" | "active" | "suspended";
  /** 표준 데이터 스키마 버전 */
  schemaVersion?: number;
  /**
   * 교회 전용 Firebase 프로젝트 공개 웹 설정 (독립형 전용).
   * 통합형에서는 공용 Firebase 설정을 사용하며 null일 수 있습니다.
   */
  firebase: ChurchFirebaseConfig | null;
  /** Firestore 루트 경로 전략: 통합형은 항상 "scoped", 독립형 기본값 "root" */
  firestoreLayout?: "root" | "scoped";
  /** 체험용 가상 교회 여부 */
  isDemo?: boolean;
}

export interface ChurchAccessGrant {
  active: boolean;
  memberId?: string | null;
  roles: ChurchRole[];
  /** 서버가 역할 묶음에서 계산해 저장한 평탄화 권한 키 (앱 접근·UI 제어용) */
  permissions?: string[];
  departmentIds: string[];
  /** 역할별 부서 범위 (예: [{ roleId: "accountant", departmentId: "education" }]) */
  roleAssignments: ChurchRoleAssignment[];
  displayName?: string;
}

/**
 * `users/{uid}/memberships/{churchId}` 서버 관리 색인.
 * 교회 선택 목록 표시 전용이며, 접근 권한의 근거로 사용하지 않습니다.
 */
export interface UserChurchMembership {
  churchId: string;
  churchName: string;
  status: "active" | "suspended";
  roleSummary?: string[];
  updatedAt?: string;
}

/**
 * `platformAdmins/{uid}` 하나복 운영 권한.
 * 플랫폼 운영 권한만으로는 교회 재정·교적 열람을 허용하지 않습니다.
 */
export interface PlatformAdminGrant {
  active: boolean;
  level?: "SUPER_ADMIN" | "OPERATOR";
  displayName?: string;
}

export interface UnifiedRuntimeConfig {
  mode: TenantMode;
  firebase: ChurchFirebaseConfig | null;
}

export interface TenantResolution {
  churchId: string | null;
  source: "path" | "query" | "subdomain" | "storage" | "none";
  moduleId: HanabokModuleId | null;
  routeKind?: "portal" | "module" | "platform-admin" | "church-admin" | "approvals" | "settings" | "login" | "register";
}
