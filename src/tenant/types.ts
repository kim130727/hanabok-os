export type StorageProviderKind = "b2" | "r2" | "local";

export type HanabokModuleId = "office" | "erp" | "members";

export type ChurchRole =
  | "CHURCH_ADMIN"
  | "PASTOR"
  | "MINISTER"
  | "FINANCE"
  | "MEMBER";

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
   * 교회 전용 Firebase 프로젝트 공개 웹 설정.
   * null이면 로컬 체험(데모) 모드로 동작합니다.
   */
  firebase: ChurchFirebaseConfig | null;
  /** Firestore 루트 경로 전략: 독립 프로젝트 기본값 "root", 하위 경로 호환 시 "scoped" */
  firestoreLayout?: "root" | "scoped";
  /** 체험용 가상 교회 여부 */
  isDemo?: boolean;
}

export interface ChurchAccessGrant {
  active: boolean;
  roles: ChurchRole[];
  departmentIds: string[];
  displayName?: string;
}

export interface TenantResolution {
  churchId: string | null;
  source: "path" | "query" | "subdomain" | "storage" | "none";
  moduleId: HanabokModuleId | null;
}
