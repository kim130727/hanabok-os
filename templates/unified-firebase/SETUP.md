# 하나복 OS 통합 Firebase 쉽게 연결하기

복잡한 설정을 **딱 3단계**로 나누어 진행합니다.

---

## 1단계. Firebase 콘솔에서 3가지만 준비하기

Firebase 콘솔([console.firebase.google.com](https://console.firebase.google.com))에서 `hanabok` 프로젝트를 열고 아래 3가지를 합니다.

### ① 로그인 기능 켜기
1. 왼쪽 메뉴 **빌드 → Authentication** 클릭
2. **Sign-in method** 탭 → **이메일/비밀번호** → **사용 설정** 켜고 저장

### ② 보안 규칙 붙여넣기
1. 왼쪽 메뉴 **빌드 → Firestore Database** → **규칙(Rules)** 탭 클릭
2. 이 프로젝트의 `templates/unified-firebase/firestore.rules` 파일 내용을 **전체 복사**해서 붙여넣고 **게시(Publish)** 클릭

### ③ 설정값 2개 복사하기
1. **웹 앱 설정 (`os` 앱)**
   - 왼쪽 상단 톱니바퀴(프로젝트 설정) → **일반** 탭 → 아래 **내 앱**에서 `os` 웹 앱 선택
   - `firebaseConfig` 안에 있는 4개 값 확인: `apiKey`, `authDomain`, `projectId`, `appId`
2. **서버용 키 파일 (서비스 계정 JSON)**
   - 같은 프로젝트 설정 화면 → **서비스 계정** 탭 클릭
   - **새 비공개 키 생성** 버튼 클릭 → `.json` 파일이 PC에 다운로드됨
   - *(주의: 이 파일은 비밀번호와 같으니 Git에 올리거나 남에게 공유하지 마세요)*

---

## 2단계. 내 PC에서 먼저 테스트하거나 Cloudflare에 등록하기

### 방법 A) 내 PC에서 먼저 돌려보기 (추천)
프로젝트 폴더(`c:\hanabok_projects\hanabok-os`)에 `.dev.vars` 파일을 만들고 아래 3줄을 채워 넣습니다.  
*(이미 `.gitignore`에 포함되어 있어 Git에 올라가지 않습니다.)*

```env
UNIFIED_FIREBASE_PUBLIC_JSON={"apiKey":"복사한값","authDomain":"hanabok.firebaseapp.com","projectId":"hanabok","appId":"복사한값"}
FIREBASE_SERVICE_ACCOUNT_JSON={"type":"service_account", ... 다운로드한 JSON 파일 내용을 한 줄로 붙여넣기 ...}
BOOTSTRAP_ADMIN_SECRET=원하는비밀번호아무거나1234
```

*(파일 업로드/다운로드까지 테스트할 때만 `SHARED_STORAGE_JSON`을 추가로 넣으면 됩니다. 관리자센터·로그인·결재 테스트는 위 3줄만으로 바로 됩니다!)*

그다음 터미널에서 실행합니다:
```powershell
npm run build
npx wrangler dev
```

### 방법 B) Cloudflare 실제 서버에 등록하기
PowerShell에서 아래 명령어를 하나씩 입력하고, 물어볼 때 값을 붙여넣고 엔터를 누릅니다.

```powershell
npx wrangler secret put UNIFIED_FIREBASE_PUBLIC_JSON
npx wrangler secret put FIREBASE_SERVICE_ACCOUNT_JSON
npx wrangler secret put BOOTSTRAP_ADMIN_SECRET
```
그다음 배포합니다:
```powershell
npm run build
npx wrangler deploy
```

---

## 3단계. 최초 최고관리자 등록하고 첫 교회 만들기 (1회)

1. 브라우저에서 `/admin` 주소로 접속합니다. (로컬이면 `http://localhost:8787/admin`)
2. **최초 운영자 계정 만들기**로 이메일·비밀번호 회원가입을 합니다.
3. 화면에 나오는 **최초 최고관리자 1회 등록** 칸에 2단계에서 정한 `BOOTSTRAP_ADMIN_SECRET`을 입력하고 버튼을 누릅니다.
4. 이제 최고관리자 화면이 열립니다!
   - 왼쪽에서 **첫 교회 등록** → 발급된 **초대 링크**를 복사해 브라우저에서 열면 교회 관리자까지 바로 연결됩니다.
5. 등록이 끝난 뒤에는 보안을 위해 `BOOTSTRAP_ADMIN_SECRET`을 삭제합니다:
   - 로컬: `.dev.vars`에서 해당 줄 삭제
   - Cloudflare: `npx wrangler secret delete BOOTSTRAP_ADMIN_SECRET`
