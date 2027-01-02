# 하나복 OS (Hanabok Multi-tenant Web App)

[기술 문서](docs/README.md) · [향후 개발](todo/README.md)

> **프로그램은 하나로 운영하되, 교회의 데이터와 파일은 각 교회가 독립 소유하는 멀티테넌트 교회 통합 업무 플랫폼**

하나복 OS는 **Office(문서 편집)**, **ERP(재정·전자결재)**, **Members(교적관리)**를 하나의 공용 웹앱(Cloudflare Pages + Functions)으로 통합 제공합니다.  
각 교회는 자체 **Firebase 프로젝트(Auth + Firestore)**와 **비공개 S3 호환 Storage 버킷(Backblaze B2 또는 Cloudflare R2)**을 연결해 데이터를 완전히 독립 관리합니다.

## 주요 특징

- **단일 웹앱 배포**: 하나복을 업데이트하면 모든 교회가 별도 소스 복제나 패키지 조립 없이 즉시 최신 기능을 사용합니다.
- **교회별 완전 독립 DB/인증**: `initializeApp(churchFirebaseConfig, churchId)` 동적 풀을 통해 교회별 Firebase 프로젝트에 직접 연결합니다.
- **교회별 비공개 Storage (B2 / R2)**: Cloudflare Pages Functions(`/api/storage/presign`)가 해당 교회의 Firebase ID Token을 암호학적으로 검증한 뒤, 교회 전용 버킷에 대한 AWS SigV4 Presigned URL을 발급합니다.
- **공개 홈페이지 독립 운영**: 각 교회 홈페이지(예: `saenuree3`)는 별도로 운영하고, 업무 포털 링크로 하나복 OS(`/c/{churchId}`)에 연결합니다.

## 모듈 수동 동기화 (원할 때만 반영)

기존 `hanabok-office`, `hanabok-erp`, `hanabok-members` 저장소에서 독립 개발한 뒤, `hanabok-os`에 반영하고 싶을 때 아래 명령으로 최신 소스를 가져올 수 있습니다.

```powershell
# 전체 모듈 한 번에 가져오기
npm run sync:modules

# 특정 모듈만 선택해서 가져오기
npm run sync:office
npm run sync:erp
npm run sync:members
```

동기화한 커밋 이력은 `src/modules/SYNC_MANIFEST.json`에 자동 기록됩니다. 동기화 후 `npm test`와 `npm run build`를 확인한 뒤 push하면 Cloudflare Pages에 배포됩니다.

## 로컬 실행

```powershell
npm install
npm test
npm run build
npm run dev
```

## 문서

- [멀티테넌트 아키텍처 명세서 v2.0](docs/MULTITENANT_ARCHITECTURE.md)
- [새 교회 온보딩 가이드 (Firebase + B2/R2)](templates/church-firebase/ONBOARDING.md)
- [OS 운영 안내와 기술 명세](docs/README.md)
