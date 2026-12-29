# 새 교회 온보딩 가이드 (독립 Firebase + Backblaze B2 / Cloudflare R2)

하나복 공용 웹앱에 새 교회를 연결하는 절차입니다. 교회는 소스 코드를 복제하거나 별도로 배포할 필요가 없으며, 자체 데이터와 파일 저장소만 준비하면 됩니다.

## 1. 교회 전용 Firebase 프로젝트 준비

1. [Firebase 콘솔](https://console.firebase.google.com)에서 교회 전용 프로젝트를 생성합니다.
2. **Authentication → Sign-in method**에서 **이메일/비밀번호**를 활성화합니다.
3. **Cloud Firestore** 데이터베이스를 생성합니다(권장 리전: `asia-northeast3` 서울).
4. `templates/church-firebase/firestore.rules`를 Firestore 보안 규칙에 배포합니다.
5. 최초 관리자 계정을 가입시킨 뒤 Firestore `access/{관리자UID}` 문서를 생성합니다:
   ```json
   {
     "active": true,
     "roles": ["CHURCH_ADMIN", "PASTOR", "FINANCE"],
     "departmentIds": [],
     "displayName": "교회 관리자"
   }
   ```
6. **프로젝트 설정 → 일반 → 내 앱(웹)**에서 `apiKey`, `authDomain`, `projectId`, `appId`를 복사합니다.

## 2. 교회 전용 비공개 Storage 버킷 준비 (Backblaze B2 또는 Cloudflare R2)

### Backblaze B2 사용 시
1. B2에서 **Private** 버킷을 생성합니다(예: `mychurch-hanabok-files`).
2. **App Keys**에서 해당 버킷 전용 Read/Write 키(`keyID`, `applicationKey`)를 발급합니다.
3. 버킷의 **CORS Rules**에 하나복 공용 웹앱 도메인(`https://app.hanabok.org`)의 `GET`, `PUT`, `HEAD` 요청을 허용합니다.
4. S3 호환 엔드포인트(예: `https://s3.us-west-004.backblazeb2.com`)와 리전(`us-west-004`)을 확인합니다.

### Cloudflare R2 사용 시
1. R2에서 비공개 버킷을 생성합니다.
2. **Manage R2 API Tokens**에서 해당 버킷 전용 S3 API 토큰(`Access Key ID`, `Secret Access Key`)을 발급합니다.
3. 버킷 CORS 정책에 하나복 공용 웹앱 도메인의 `GET`, `PUT`, `HEAD` 요청을 허용합니다.
4. S3 엔드포인트(`https://<ACCOUNT_ID>.r2.cloudflarestorage.com`)와 리전(`auto`)을 확인합니다.

## 3. 하나복 공용 웹앱에 교회 등록

Cloudflare Pages 환경 변수에 교회를 추가합니다:
- `TENANT_PUBLIC_JSON`: 교회 ID, 교회명, 로고/홈페이지 URL, Firebase 공개 웹 설정
- `TENANT_STORAGE_JSON` (Secret): 교회 ID별 S3 엔드포인트, 리전, 버킷명, Access Key, Secret Key, `firebaseProjectId`

등록이 완료되면 `https://app.hanabok.org/c/{churchId}` 로 바로 접속할 수 있습니다.
