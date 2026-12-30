# 03. 공통 업무 명령 API

v0.1의 인터페이스는 애플리케이션 내부 함수다. 아래 타입은 구현 방향이며 Command와 Result의 정확한 형태는 [요청](schemas/command.schema.json)과 [응답](schemas/result.schema.json)으로 정의한다.

```ts
interface BusinessExecutor {
  execute(context: TrustedContext, command: Command): Promise<Result>
  getOperation(context: TrustedContext, operationId: string): Promise<Result>
}
```

TrustedContext에는 호스트가 확인한 교회, 사용자, 세션, 권한, 실행 위치와 필요한 경우 활성 문서·탭 버전이 들어간다. JSON 요청에서 이 값을 받지 않는다. 서버는 웹의 컨텍스트를 그대로 신뢰하지 않고 다시 구성한다.

## 호출 규칙

1. OS가 version, requestId, tool, input을 조립한다. 등록 명령에만 approvalRef와 idempotencyKey가 필수다. requestId는 호출별 추적 ID이고 idempotencyKey는 같은 변경 작업에서 유지하는 키다.
2. 구조 검사 → 지원 여부 → 권한 → 대상·버전·업무 규칙 → 승인 확인 → 실행 → 결과 대조 순으로 진행한다. 권한 없는 대상의 상세 정보를 오류에 포함하지 않는다.
3. 입력 배열은 1~100개, 금액은 원 단위 양의 안전한 정수다. 합계도 안전한 정수 범위 안이어야 한다. 공백뿐인 제목과 허용 목록에 없는 필드 키는 거부한다.
4. 응답의 version, requestId, tool은 실행 명령과 같아야 한다. succeeded는 해당 도구의 완료 조건을 충족할 때만 반환한다. ok 값이나 HTTP 성공만으로 판정하지 않는다.

## 상태와 오류

| 상태 또는 오류 | 처리 |
|---|---|
| succeeded | 도구별 output을 대조한다. 미리보기와 저장 완료를 구분한다. |
| failed / INVALID_INPUT | 요청을 수정한 뒤 새 호출을 만든다. |
| failed / UNSUPPORTED | 미지원 경로, 비활성 도구, 버전 차이. 수동 화면으로 연결한다. |
| failed / FORBIDDEN | 권한 부족 또는 승인 불일치. 자동 재시도하지 않는다. |
| failed / STALE | 대상·버전·확인 유효기간 변경. 재조회하고 다시 검토한다. |
| failed / CONFLICT | 같은 키에 다른 입력 또는 중복 대상. 충돌 내역을 검토한다. |
| failed / DEPENDENCY_FAILED | 변경이 없음을 확인한 의존 서비스 오류. 재호출 여부를 사용자가 선택한다. |
| failed / CANCELLED | 실행 전에 취소됐거나 변경이 없음을 확인했다. |
| unknown | 등록 요청의 반영 여부가 불명확하다. operationId로 확인할 때까지 재등록을 막는다. |

등록된 도구의 정상 요청이 성립하기 전 발생한 형식 오류와 미등록 이름은 호출 경계에서 거부한다. 해당 경우 Result를 임의로 만들어 반환하지 않는다. 검증 가능한 명령의 업무 오류에 위 실패 응답을 적용한다.

**중복 처리**는 교회·사용자·도구·키의 조합으로 관리한다. 동일 입력은 기존 처리 기록을 확인하고 결과를 현재 요청 ID에 대응시킨다. 다른 입력은 거부한다. 서버가 쓰기 전에 작업 기록을 확보한다. 응답 자체가 유실되면 동일 키로 기존 작업을 먼저 찾는다. getOperation은 최초 실행의 결과를 돌려주며 실행 권한과 조회 권한을 별도로 확인한다.
