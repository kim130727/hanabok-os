# 08. ERP 연동

hanabok-erp의 src/features/erp/ErpWorkspace.tsx는 지출 입력을 lines 배열로 구성한다. [OS 어댑터](../../src/adapters/erpAdapter.ts)는 현재 최상위 금액을 읽는다. erp.preview_expense는 제품에 추가할 순수 계산 함수로 정의하며 기존 POST를 호출하지 않는다.

| 도구 입력 | 기존 양식 대응 | 검증 |
|---|---|---|
| budgetVersionId | budget_version_id | 선택한 회계연도의 현재 버전 |
| departmentId | department_id | 사용자가 접근 가능한 부서 |
| title | title | 양쪽 공백 제거 후 비어 있지 않음 |
| lines[].budgetLineId | lines[].budget_line_id | 해당 버전·부서의 지출 과목 |
| lines[].amountKrw | lines[].amount | 원 단위 양의 정수 |

총액은 lines의 amountKrw 합으로 계산한다. 중복 과목은 합치기 전에 사용자에게 확인하고 입력을 다시 받는다. 합계가 안전한 정수 범위를 넘으면 거부한다. output.totalKrw와 lineCount를 화면과 대조한다. 과목과 버전을 확인할 수 없으면 진행을 중단한다. 로컬 예산 예시는 합성 실증에만 사용한다.

## 별도 저장 기능을 열기 위한 선행 조건

- 지출 생성, 지급, 결재 초안 경로를 HTTP 메서드와 전체 경로로 구분한다. 미지원 요청은 명시적으로 거부한다.
- 200,000원과 150,000원의 배분·과목이 재조회 후에도 보존되어야 한다. 지출 ID와 결재 문서 ID를 서로 대체하지 않는다.
- functions/flow.ts의 상태 전환과 functions/store.mjs의 트랜잭션, OS의 교회별 권한 모델을 대조한다. 서버가 거부한 요청을 화면에서 성공으로 표시하지 않는다.

전자결재 기안, 상신, 승인, 지급은 각각 독립 작업이다. 이 계약의 성공은 미저장 지출 양식이 준비됐다는 의미만 갖는다.
