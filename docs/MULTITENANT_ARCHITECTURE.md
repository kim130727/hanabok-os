# 하나복 공용 멀티테넌트 웹앱 아키텍처 명세서 (v2.0)

- **전환 배경**: 기존 npm 패키지(`.tgz`)·호스트별 자동 업데이트 PR 봇·플러그인 조립 방식의 높은 복잡도와 유지보수 부담을 제거하고, **단일 공용 웹앱 + 교회별 독립 DB/Storage** 멀티테넌트 구조로 전면 전환한다.
- **핵심 원칙**: **"프로그램은 하나복이 중앙에서 개발·배포하고, 데이터와 파일은 각 교회가 독립 소유한다."**

---

## 1. 전체 구조

```mermaid
flowchart TD
    subgraph PublicWeb["교회별 독립 공개 홈페이지"]
        H1["새누리3교회 홈페이지 (saenuree3)"]
        H2["A교회 홈페이지"]
        H3["B교회 홈페이지"]
    end

    subgraph CentralApp["하나복 공용 웹앱 (hanabok-os · Cloudflare Pages + Functions)"]
        Router["교회 식별 (Subdomain / Path / Query)"]
        Modules["통합 업무 모듈: Office · ERP · Members"]
        AuthGate["교회별 Firebase Auth 동적 연결"]
        StorageWorker["Storage API Worker (/api/storage/presign)\nFirebase ID Token 검증 + SigV4 서명"]
    end

    subgraph Tenant1["새누리3교회 독립 인프라"]
        DB1["전용 Firebase\n(Auth + Firestore)"]
        ST1["전용 비공개 버킷\n(Backblaze B2 / Cloudflare R2)"]
    end

    subgraph Tenant2["A교회 독립 인프라"]
        DB2["전용 Firebase\n(Auth + Firestore)"]
        ST2["전용 비공개 버킷\n(Backblaze B2 / Cloudflare R2)"]
    end

    H1 -->|업무 포털 이동| Router
    H2 -->|업무 포털 이동| Router
    H3 -->|업무 포털 이동| Router

    Router --> AuthGate
    AuthGate --> Modules
    AuthGate -.->|동적 initializeApp| DB1
    AuthGate -.->|동적 initializeApp| DB2
    Modules -->|문서·첨부파일 요청| StorageWorker
    StorageWorker -->|Presigned URL| ST1
    StorageWorker -->|Presigned URL| ST2
```

---

## 2. 핵심 설계 요소

### 2.1 교회 식별 (Tenant Resolution)
하나복 공용 웹앱은 다음 우선순위로 현재 접속한 교회를 식별한다.
1. **URL 경로**: `/c/{churchId}/...` (예: `https://app.hanabok.org/c/saenuree3/office`)
2. **쿼리 파라미터**: `?church={churchId}` (예: `https://app.hanabok.org/?church=saenuree3`)
3. **서브도메인**: `{churchId}.hanabok.org` (예약어 `www`, `app`, `api`, `preview` 제외)
4. **로컬 선택 이력**: 마지막으로 선택한 교회 또는 교회 선택 화면 표시

### 2.2 완전 독립형 DB·인증 (Dynamic Firebase Pool)
- 각 교회는 자체 **Firebase 프로젝트**(Authentication + Cloud Firestore)를 생성·소유한다.
- 하나복 공용 웹앱은 교회 식별 후 해당 교회의 공개 Firebase 웹 설정(`apiKey`, `authDomain`, `projectId`, `appId`)을 로드하고, `initializeApp(config, churchId)`로 격리된 Firebase 인스턴스를 동적 생성한다.
- 교회 간 데이터·계정·세션이 물리적으로 완전히 분리되며, 서비스 종료 시 교회가 자체 Firebase 프로젝트를 그대로 보유한다.
- 표준 보안 규칙(`templates/church-firebase/firestore.rules`)을 각 교회의 Firebase 프로젝트에 배포한다.

### 2.3 S3 호환 비공개 Storage (Backblaze B2 & Cloudflare R2)
- 각 교회는 자체 **비공개 버킷**(Backblaze B2 또는 Cloudflare R2)을 소유한다.
- 브라우저는 스토리지 비밀키를 절대 받지 않는다.
- 파일 업로드/다운로드 흐름:
  1. 클라이언트가 현재 교회의 Firebase Auth에서 발급받은 `ID Token`을 `Authorization: Bearer <token>` 헤더에 담아 `POST /api/storage/presign` 호출.
  2. Cloudflare Worker가 Google 공개키(JWKS)로 `ID Token`의 서명·만료·`aud`/`iss`(= 해당 교회의 `projectId`)를 검증.
  3. Worker가 해당 교회의 Firestore `access/{uid}`(또는 커스텀 클레임)를 확인해 활성 소속 및 권한 검증.
  4. 검증 통과 시 Cloudflare 비밀 환경변수(`TENANT_STORAGE_JSON`)에서 해당 교회의 S3 호환 엔드포인트·버킷·키를 읽어 **AWS Signature V4 Presigned URL**(유효시간 5분)을 생성해 반환.
  5. 클라이언트가 Presigned URL로 B2/R2 버킷과 직접 파일을 송수신.

### 2.4 교회별 공개 홈페이지 독립 운영
- `saenuree3`는 새누리3교회 공개 홈페이지로 독립 유지한다.
- 기존 `saenuree3`의 복잡한 npm tarball(`.tgz`) vendor 의존성, 자동 업데이트 PR 봇, 계약 검증 파이프라인은 폐기한다.
- 홈페이지에서 업무 포털(Office·ERP·Members)로 이동 시 하나복 공용 웹앱(`VITE_HANABOK_APP_URL`)으로 연결한다.

---

## 3. 새 교회 온보딩 절차 (요약)
1. 교회가 자체 Firebase 프로젝트 생성 → Email/Password Auth 활성화 → Firestore 생성 → `templates/church-firebase/firestore.rules` 배포.
2. 교회가 Backblaze B2 또는 Cloudflare R2에서 비공개 버킷 및 S3 호환 API 키 생성 (CORS 허용: 하나복 공용 웹앱 도메인).
3. 하나복 중앙 설정(`TENANT_PUBLIC_JSON`, `TENANT_STORAGE_JSON`)에 해당 교회 ID와 연결 정보 등록.
4. 즉시 `https://app.hanabok.org/c/{churchId}` 로 접속하여 Office·ERP·Members 전체 기능 사용.
