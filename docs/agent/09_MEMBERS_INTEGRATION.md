# 09. Members 연동

hanabok-members의 src/contracts/workspace.ts와 src/adapters/hostAdapter.ts가 기준이다. [OS 포트](../../src/adapters/membersAdapter.ts)의 stageImport와 applyImport는 현재 고정된 빈 결과를 돌려준다. 두 서버 도구는 아래 요구가 구현되기 전까지 사용하지 않는다.

## 검사

사용자가 선택한 합성 CSV를 교회별 임시 저장소에 두고 fileRef만 전달한다. 첫 실증은 UTF-8 CSV로 제한한다. 파일 크기·행 수 한도와 허용 열을 먼저 구성한다. XLSX는 별도 파서와 수식 처리 시험 이후 추가한다.

| 기존 ImportBatch | 제안 출력 | 의미 |
|---|---|---|
| id | batchId | 서버가 발급한 참조로 변환 |
| 별도 확장 | batchVersion | 파일 내용, 열 매핑, 검사 결과를 고정하는 버전 |
| summary.total_rows | total | 헤더를 제외한 데이터 행 수 |
| valid_rows, duplicate_rows, error_rows | valid, duplicate, invalid | 서로 겹치지 않는 행 분류 |

빈 파일은 INVALID_INPUT이다. 오류 행을 먼저 분류하고 나머지에서 파일 내 중복과 기존 교인 중복 후보를 분리한다. total = valid + duplicate + invalid를 검사한다. 검토 화면은 보호된 조회를 통해 원본 행 번호와 사유를 표시한다. 모델에는 집계만 제공한다.

## 적용

기존 applyImport(batchId)는 선택 행을 받지 않는다. 일부 행을 선택한 상태에서 기존 함수로 전체 배치를 적용하지 않는다. 신규 서버 함수는 batchId, batchVersion, rowIds를 받아 승인된 유효 행만 한 트랜잭션으로 등록한다. 최대 100행이며 중복 후보나 다른 배치 행은 거부한다. 재검사 시점에 새 중복이 생기면 전체 적용을 중단하고 재검토한다.

성공 시 created가 선택 행 수와 같고 receiptId로 재조회할 수 있어야 한다. 일부만 저장될 수 있는 구현은 활성화하지 않는다. 응답 유실 시 기존 작업을 확인하고 자동 재등록하지 않는다. 예제 4행은 신규 2행, 중복 1행, 오류 1행으로 구성한다.
