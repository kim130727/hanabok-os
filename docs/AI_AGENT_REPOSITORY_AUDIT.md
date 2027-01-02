# 하나복 AI 에이전트 도입을 위한 6개 저장소 분석과 설계 결정

2026-12-30 · 로컬 체크아웃 기준 · [개발 기획안](../todo/AI_AGENT_DEVELOPMENT_PLAN.md) · [Office 기능별 대조표](./OFFICE_AGENT_FEATURE_AUDIT.csv)

## 1. 결정

**첫 버전은 OS가 제품의 TypeScript 함수를 직접 호출한다. 제품별 MCP 서버와 별도 AI 저장소는 도입하지 않는다.** 업무 규칙과 명령은 원본 제품에서 유지하고 OS는 교회·사용자 확인, 도구 선택, 검토, 실행 기록과 제품 간 순서를 맡는다. 브라우저는 OS의 작업을 표시하고 사용자가 선택한 로컬 자원만 연결한다.

이유는 세 가지다.

1. OS는 세 제품의 소스를 이미 같은 웹앱 안에서 실행한다. Office는 열린 탭과 문서 버전에 의존하고 ERP와 Members는 호스트 구현을 주입받는다. 기존 진입점을 유지하면 새 서버 없이 첫 시나리오를 시험할 수 있다.
2. 현 단계의 주요 결함은 제품과 OS 사이의 요청·응답 불일치다. 전송 방식을 바꿔도 0원 초안과 허위 성공 응답이 그대로 노출된다.
3. 기존 MCP 문서들은 선택적 AI와 조회·생성 도구를 제안한다. 독립 클라이언트가 실제로 소비하는 MCP 서비스나 공통 실행 계약은 이번 조사에서 확인되지 않았다.

**재검토 조건**은 외부 MCP 클라이언트 연동이나 별도 프로세스에서 같은 도구를 호출해야 하는 구체적 요구가 생기는 시점이다. 별도 프로세스만 필요하면 기존 HTTP API와도 비교한다. 도입 시 OS 쪽 어댑터 한 곳에서 검증된 조회 도구 하나를 먼저 노출한다. 직접 호출과 권한 거부·결과·감사 기록이 일치해야 확대한다. 독립 배포 주체가 실제로 갈릴 때 제품별 서버를 검토한다. 도구 수는 기능 개수로 미리 정하지 않는다.

## 2. 조사 범위와 근거

루트에서 확인한 Git 저장소 6개의 추적 파일 목록을 전수 집계했다. 아래 코드는 ts, tsx, mjs, js, rs, rules, py, cjs, jsx 확장자 기준이며 테스트와 OS 복사본이 포함된다. 테스트 파일은 경로에 `tests/`가 있는 코드만 센다. Markdown에는 과거 설계가 포함된다.

| 저장소 | 커밋 | 전체 | 코드 | 테스트 파일 | Markdown |
|---|---|---:|---:|---:|---:|
| hanabok-os | ec68005 | 345 | 278 | 3 | 6 |
| hanabok-office | 0f8c554 | 2,040 | 440 | 78 | 191 |
| hanabok-erp | 34488e0 | 125 | 40 | 5 | 48 |
| hanabok-members | ad11524 | 102 | 20 | 1 | 47 |
| hanabok-browser | 7f57f36 | 98 | 18 | 0 | 2 |
| saenuree3 | 0d843ce | 153 | 57 | 7 | 50 |

총 2,863개 경로를 집계하고 코드 853개에서 MCP SDK·서버·도구 등록 및 호출 표식(`modelcontextprotocol`, `McpServer`, `registerTool(`, `tools/list`, `tools/call`)을 검색했다. 일치한 코드는 0개다. 자체 구현이 전혀 없다는 증명은 아니다. ERP·Members·saenuree3의 `docs/archive/MCP_ARCHITECTURE.md`는 Git 내용이 같고 Office의 `docs/archive/인공지능과_모델_컨텍스트_프로토콜_설계.md`에도 같은 방향이 기록돼 있다. Browser 기획안 9장도 같은 권한 원칙을 둔다.

핵심 진입점과 저장 경로는 직접 추적했다. 모든 코드 줄의 수동 검토, 3,000개 기능의 실제 동작 검증, 운영 배포 상태 확인은 범위 밖이다. 비밀 설정, 실제 첨부와 운영 데이터는 사용하지 않았다. OS는 조사 중 dde274a에서 ec68005로 바뀌었다. 변경된 글꼴 공급자와 Vite 설정은 최종 비교에 반영했다.

## 3. 제품 원본에서 OS까지

[동기화 스크립트](../scripts/sync-modules.mjs)와 [동기화 기록](../src/modules/SYNC_MANIFEST.json)을 확인하고 상대 경로와 Git blob ID를 비교했다.

| 원본 → OS의 src/modules 하위 | 일치 / 전체 | 해석 |
|---|---:|---|
| Office src → office | 224 / 225 | 유일한 차이는 adapters/office/kimjungchulFontProvider.ts |
| ERP src → erp | 15 / 15 | 화면과 클라이언트 코드 일치 |
| ERP contracts → contracts | 4 / 4 | v1 계약 일치 |
| Members src → members | 11 / 11 | 화면과 포트 일치 |

위 네 경로에서 빠지거나 추가된 파일은 없다. Office 글꼴은 별도 복사 대상이다. ERP의 `functions/`와 `adapters/`, Office의 `specs/`는 이 방식으로 가져오지 않는다. 동기화 전 글꼴 차이를 원본 또는 OS 설정에 반영할지 결정해야 한다. 이번에는 동기화를 실행하지 않았다.

[HanabokShell](../src/shell/HanabokShell.tsx)은 교회 선택과 로그인·접근 상태를 확인하고 각 모듈에 별도 어댑터를 주입한다. [Worker](../functions/worker.ts)의 라우팅은 교회 검색, 테넌트 설정, 상태, 저장소 서명 중심이다. 아래 경로의 차이가 실제 사용 가능 범위를 결정한다.

| 업무 | 제품 진입점 | OS 실행 경로 | 현재 판단 |
|---|---|---|---|
| 문서 편집 | HanabokOfficeWorkspace | [Office 포트](../src/adapters/officeAdapter.ts) → 편집기·Firestore·파일 저장소 | 선택한 사본으로 실증 가능 |
| 재정 | ErpWorkspace | [ERP 요청 함수](../src/adapters/erpAdapter.ts) → 로컬 자료와 일부 Firestore | 금액·경로 계약 수정 전 쓰기 보류 |
| 전자결재 | Portal, Editor, gateway | 셸은 ErpWorkspace를 렌더링하며 ERP Functions를 직접 연결하지 않음 | 독립 제품의 결재 처리와 OS를 구분 |
| 교적 | MembersWorkspace | [교적 포트](../src/adapters/membersAdapter.ts) → 교인 컬렉션과 메모리 배열 | 단건과 일괄 처리를 구분 |
| 전용 브라우저 | RightPanel | MockDataProvider와 예시 응답 | OS 작업 상태 연결 필요 |
| 교회 홈페이지 | frontend/src/App.tsx | 업무 이관 안내 | 공개 사이트의 옛 컴포넌트 재활성화 제외 |

## 4. 제품별 재사용 판단

### Office

`docs/하나복오피스 3000기능 종합.md`에서 처음 등장하는 기능 ID별 이름을 추출하고 `specs/*/*.json`과 대조했다. CSV 경로는 Office 저장소 기준이다. 3,000개 ID가 모두 고유하며 상세 계약 928개의 경로를 확인했다.

| 구분 | 전체 | 상세 계약 | 계약 없음 |
|---|---:|---:|---:|
| DOCX | 700 | 480 | 220 |
| XLSX | 1,300 | 203 | 1,097 |
| PPTX | 700 | 32 | 668 |
| CORE | 300 | 213 | 87 |
| 합계 | 3,000 | 928 | 2,072 |

계약 중 834개가 편집 가능으로 선언되어 있고 94개는 편집 불가다. 928개 모두 `verified=false`다. 빈칸은 계약 부재를 뜻한다. `reports/compatibility.json`의 구현 참고치 1,710개와 상세 계약 수는 집계 대상이 다르다. HWP/HWPX는 이 네 분류에서 별도 집계되지 않으므로 rhwp 기능을 별도로 검증한다.

- `src/adapters/office/templateBinder.ts`의 `prepareTemplateBindings`와 `buildBoundOfficeBinary`로 입력 검증과 사본 생성을 분리한다. 첫 실증은 합성 DOCX 템플릿의 필드 미리보기와 사본 생성이다.
- `commandAdapter.ts`의 선택 영역·실행 가능 여부를 확인한다. `commandRouting.ts`의 `applyCommandGroup`은 같은 버전과 활성 탭을 요구한다. 이를 지원하는 엔진에서만 묶음 편집을 사용한다. 탭 전환 또는 버전 변경 시 계획을 폐기한다.
- OS의 `saveDocumentBytes`는 저장 전 원격 버전 일치 확인이 보이지 않고 메타데이터 갱신 오류를 무시한다. 파일과 메타데이터가 모두 확인되기 전에는 저장 완료로 표시하지 않는다. 초안은 자동 저장과 분리한다.

### ERP

`src/host.ts`의 gateway, `src/workspace.ts`의 결재 조회·상신 계약, `functions/flow.ts`의 compose·submitExpense, `functions/store.mjs`의 트랜잭션과 활성 사용자 검사를 재사용 후보로 둔다. `functions/index.mjs`는 Firebase 토큰을 검증한다. ERP의 users 기반 권한과 OS의 access 기반 역할은 다르다. 교회별 데이터 경로와 역할 대응표를 먼저 정하고, 비즈니스 규칙은 ERP에 유지한다.

OS의 예산 분기는 로컬 예시 과목과 관리 가능 플래그를 반환한다. 실제 예산 확인 근거로 쓰지 않는다. 아래는 Firebase 없이 데모 어댑터를 직접 호출한 재현 결과다.

| 요청 | 관찰 결과 | 수정 후 통과 기준 |
|---|---|---|
| POST /api/v1/erp/expenses/ 에 lines 한 건, amount 350000 | total_amount 0, DRAFT | 배분 합계 350000과 과목을 보존하고 재조회 |
| POST /api/v1/erp/expenses/1/payments/ 에 amount 350000 | 신규 DRAFT, paid_amount 0 | 미지원이면 명시적 거부. 지원하면 기존 지출의 지급 결과만 반환 |
| POST /api/eapproval/draft | ok true, 문서 ID 없음 | 지원 전 거부. 지원 후에는 결재 문서 ID와 상태 확인 |

`src/features/erp/ErpWorkspace.tsx` 310행의 입력은 lines 배열이고 OS는 최상위 total_amount 또는 amount만 읽는다. 365행의 지급 요청도 OS의 넓은 경로 조건에 걸린다. 화면은 요청 성공 후 지급 확정 문구를 표시할 수 있다. 경로와 메서드를 정확히 구분하고 지원하지 않는 경로의 일반 성공 반환을 제거한다. 기존 화면과 에이전트 양쪽에서 같은 회귀 테스트를 적용한다.

### Members

`src/contracts/workspace.ts`에는 개인·가족·조직·출석·목양·일괄 등록 계약이 있다. `src/adapters/hostAdapter.ts`는 stageImport와 applyImport 요청 및 409 충돌 처리를 제공한다. 실제 파일 처리와 저장은 호스트가 맡는다.

- OS는 단건 생성·수정에 Firestore를 사용하지만 수정 실패를 무시하고 메모리 값을 반환할 수 있다. 세션별 숫자 ID, 저장 실패 시 복구, 변경 버전 비교를 먼저 점검한다.
- OS에서 합성 CSV 한 행을 stageImport에 전달하니 총 행 수가 0이었다. applyImport도 생성 0, 건너뜀 0을 반환했다. 소스상 두 메서드는 고정 응답이다. 파일 파싱, 행별 오류·중복 후보, 검토한 배치만 적용, 재시도 중복 방지가 필요하다.
- 출석·목양·가족·그룹·조직은 현재 포트의 메모리 배열에 의존한다. 빈 배열을 실제 통계 0으로 보고하지 않는다. 미성년자 연락처와 목양 자료는 초기 도구에서 제외한다.

### Browser와 saenuree3

Browser의 `src/core/dataProvider.ts`는 MockDataProvider를 선택하고 `src/components/RightPanel.tsx`는 예시 응답을 만든다. `src-tauri/src/security.rs`의 신뢰 구분과 기존 탭·파일 기능을 유지한다. 브라우저의 표시용 역할을 OS 권한으로 전달하지 않는다. OS 세션과 활성 교회가 일치하는 작업만 표시하고 외부 탭에는 실행 권한을 주지 않는다.

saenuree3의 `AGENTS.md`는 업무 쓰기 중단을 명시하고 `frontend/src/App.tsx` 1439행 부근은 OS 이관을 안내한다. 남은 편집기·결재 소스와 contracts/v1은 비교 자료로만 사용한다. 홈페이지 로그인과 업무 권한을 분리한다.

## 5. 개발 위치와 순서

| 순서 | 위치 | 작업과 완료 기준 |
|---|---|---|
| 0 | OS 어댑터와 tests | 위 네 재현 사례를 회귀 테스트로 고정한다. 미지원·권한 거부·저장 실패가 성공으로 표시되지 않아야 한다. |
| 1 | OS src/agent, functions 및 Worker 라우팅 | 도구 목록과 입력 검증, 교회·사용자 확인, 검토 이력, 결과 검증을 구현한다. 모델 없이 합성 입력으로 실행한다. |
| 2 | Office src 및 OS | 템플릿 필드 미리보기 → DOCX 사본 → 다시 열어 값 확인. 원본 불변과 취소를 검증한다. |
| 3 | ERP src·functions 및 OS | 35만 원 양식 미리보기 → 담당자 검토. 금액 보존과 잘못된 경로 거부를 검증한 뒤 별도로 저장을 연동한다. 자동 상신·승인·지급은 제외한다. |
| 4 | Members src 및 OS | 합성 명부의 행별 검토 → 승인한 행만 적용 → 재조회. 중복과 재시도, 권한 거부를 검증한다. |
| 5 | OS와 Browser | 웹에서 완료한 작업을 사이드바에 연결한다. 교회·탭 전환 시 이전 확인이 무효화되는지 시험한다. |
| 6 | OS | 독립 소비자가 생기면 동일 도구 한 개로 MCP 연동 비용과 직접 호출 결과를 비교한다. |

공통 명세는 도구명·버전, 소유 제품, 실행 위치, 입력·결과 형식, 필요한 권한, 변경 범위, 확인 조건, 오류, 중복 방지 키, 원본 기능 ID와 테스트를 정의한다. 모델에 임의의 명령 ID나 URL을 실행하는 범용 도구를 주지 않는다. 제품은 허용된 업무 함수만 내보내고 OS가 공통 형식으로 등록한다. 제품이 OS 코드를 역으로 가져오지 않는다.

운영 쓰기 전에는 [Firestore 규칙 템플릿](../templates/church-firebase/firestore.rules)과 실제 배포 규칙을 대조한다. 템플릿의 approvals 갱신은 활성 사용자 조건만 있어 결재선 검증을 대신할 수 없다. [테넌트 경로](../src/tenant/firebasePool.ts)의 scoped 방식과 루트 컬렉션 규칙도 구분한다. [저장소 서명 경로](../functions/api/storage/presign.ts)에서 토큰 검증과 별도로 문서별 권한을 확인한다. 이는 로컬 코드 검토 결과이며 운영 환경의 설정은 확인하지 않았다.

## 6. 로컬 검증 기록

Node 20.11.0에서 각 저장소의 기본 테스트를 실행했다. OS 테스트는 교회 식별·서명·토큰 중심이라 앞의 어댑터 오류를 검출하지 못한다.

| 위치 | 명령 | 결과 |
|---|---|---|
| hanabok-os | npm.cmd test | 14/14 통과 |
| hanabok-erp | npm.cmd test | 14/14 통과 |
| hanabok-members | npm.cmd test | 8/8 통과 |
| hanabok-office | npm.cmd test | 411/412 통과 |
| saenuree3/frontend | npm.cmd test | 17/17 통과 |
| hanabok-browser | 로컬 tsc --noEmit | 통과 |
| hanabok-browser/src-tauri | cargo test --offline --locked | 2/2 통과 |

Office에서 `node --test --test-name-pattern="CORE-229" tests/template-binding.test.mjs`로 다시 실행해도 PPTX 생성 단계에서 `Cannot use import statement outside a module`이 발생했다. 자리표시자 검증문까지 도달하지 못했으므로 파일 형식 결함으로 단정하지 않는다. PPTX 도구 노출 전에 모듈 로딩을 해결하고 재시험한다.

위 결과는 로컬 단위·계약 테스트와 합성 입력에 한정된다. 브라우저 종단간 시험, Firebase 에뮬레이터 통합 시험, 실제 Office 제품 대조, 운영 권한 및 배포 검증은 수행하지 않았다.

