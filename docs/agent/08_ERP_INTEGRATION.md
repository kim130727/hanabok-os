# 08. ERP 연동

hanabok-erp의 ErpWorkspace는 lines 배열로 지출을 구성한다. [OS 어댑터](../../src/adapters/erpAdapter.ts)도 H-06A부터 [expenseAmounts](../../src/modules/erp/expenseAmounts.ts)로 항목별 금액과 총액을 검사한다. lines가 없는 기존 단일 금액 요청은 지원하며 최상위 금액과 배분 합계가 다르면 거부한다. erp.preview_expense는 같은 순수 함수를 사용하고 지출 생성 POST를 호출하지 않는다.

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

## H-06D · 실행 경계 (2027-01-02)

OS `601fdd1`의 내장 ERP, ERP main `9c97f03`, H-04E `627b543`에서 ErpWorkspace, expenseAmounts, erpReceipt, financeReport의 Git 객체를 대조했다. ERP의 functions/flow.ts와 functions/store.mjs도 두 ERP 기준에서 일치했다. OS에는 ERP 서버 트랜잭션을 복사하지 않았다.

[실행기 연결](../../src/agent/expenseSession.ts)은 web에서 erp.draft와 현재 교회, 활성 회기, 유효 예산 버전, 조직·예산 개정, 담당 부서, 활성 지출 과목의 관계를 확인한다. 호스트가 확인한 범위만 사용한다. 중복 과목은 재입력하고 가용액 초과 승인 정책을 추가하지 않는다. 입력이나 범위가 바뀌면 검토 결과를 폐기한다. 명령은 양의 안전 정수 1~100행만 받는다. [검토 화면](../../src/agent/ExpenseReview.tsx)에서는 원화 문자열을 won으로 변환한다. [합성 시험 페이지](../../tests/expense-review.html)는 루프백 Vite 개발 전용이며 운영 catalog는 비활성이다.

| 작업 | 메서드와 경로 | OS 처리 |
|---|---|---|
| 미저장 검토 | 내부 erp.preview_expense | 계산·감사만 수행 |
| 조회와 수동 생성 | GET 및 POST `/api/v1/erp/expenses/` | GET 목록, POST 초안. 예산 조회는 GET `/api/v1/erp/budgets/` |
| ERP 상신 및 지급 | POST `/api/v1/erp/expenses/{id}/submit/`, `.../{id}/payments/` | ERP 제품 서버 경로. OS 수동 어댑터는 미지원으로 거부 |
| ERP 기안·상신·결정·회수 | POST `/api/eapproval/{draft,submit,approve,reject,withdraw}` | OS ERP 어댑터 미지원 |
| OS 상신 및 결정 | POST `/api/churches/{church}/approvals`, `.../approvals/{approvalId}/decision` | 별도 [관리 API](../../src/admin/api.ts)에서 문서·교회·처리 상태 대조 |
| OS 전액 지급 | POST `/api/churches/{church}/erp/payments/{expenseId}/confirm` | [서버](../../functions/api/approvals.ts)는 원결재와 지출의 양방향 연결을 확인하고 중복 확정 방지 |

[로컬 지급](../../src/adapters/erpSettlement.ts)은 배분 순서에 따라 예약 잔액을 집행액으로 옮긴다. 배분 없는 구형 예제는 과목을 추측하지 않는다. OS 서버의 지출과 결재는 저장 키가 같은 경우에도 서로 다른 문서다. 현재 OS가 생성하는 문자열 키만으로 ERP 지급 대기 목록의 숫자형 numericId·approvalNumericId를 채울 수 없다. 누락 시 목록 조회를 차단하며 운영 연결 전 유효한 ID 대응 계약이 필요하다. 서버 부분 지급, 영속 예산 원장·거래의 원자성, 실제 권한 대응과 감사 정책은 운영 검증 대기다.
