# 하나복 공통 업무 API 및 AI Tool 기술명세서

**v0.1.0 · 2026-12-30 · 개발 중인 제품을 위한 제안 규격**

이 문서는 기존 화면과 AI가 같은 업무 함수를 호출하기 위한 경계와 검증 기준을 정한다. 제품 코드는 변경하지 않았다. 아래 도구명과 권한명은 새로 제안한 값이며 현재 배포된 API가 아니다. 첫 개발 대상은 합성 DOCX의 필드 검토와 메모리 사본 생성이다.

| 개발할 때 찾는 내용 | 명세 |
|---|---|
| 코드 소유권과 실행 위치 | [01 아키텍처](01_ARCHITECTURE.md) |
| 도구 등록, 공개 범위 | [02 Tool 계약](02_TOOL_CONTRACT.md) |
| 요청·응답·오류·재시도 | [03 Command API](03_COMMAND_API.md) |
| MCP 도입 판단과 변환 | [04 MCP 연동](04_MCP_INTEGRATION.md) |
| 작업 순서와 중단·복구 | [05 워크플로](05_AGENT_WORKFLOW.md) |
| 권한, 승인, 개인정보, 감사 | [06 보안 정책](06_SECURITY_POLICY.md) |
| 제품별 구현과 검증 | [07 Office](07_OFFICE_INTEGRATION.md) · [08 ERP](08_ERP_INTEGRATION.md) · [09 Members](09_MEMBERS_INTEGRATION.md) · [10 Browser](10_BROWSER_INTEGRATION.md) |
| 검증 방법과 도입 순서 | [11 테스트](11_TEST_STRATEGY.md) · [12 로드맵](../../todo/12_DEVELOPMENT_ROADMAP.md) |

## 처음 읽는 개발자를 위한 예시

사용자가 “교육부 교재비 35만 원을 두 과목에 나눠 입력해 줘”라고 요청한다. 두 과목과 배분액이 정해지지 않았다면 OS가 먼저 묻는다. 담당자가 20만 원과 15만 원으로 지정하면 ERP는 합계를 계산해 양식을 채운다. 화면에는 **350,000원 · 미저장**으로 표시한다. 이 단계에서 지출 기록이 생기면 실패다.

[실행 예제](examples/cases.json)의 세 번째 항목과 [요청 스키마](schemas/command.schema.json)를 함께 보면 입력 형태를 확인할 수 있다. 예제의 성공 응답은 구현 목표다. [검증 프로그램](validate.py)은 계약과 예제를 검사하며 업무를 실행하지 않는다.

## 기준과 변경 관리

[저장소 분석](../AI_AGENT_REPOSITORY_AUDIT.md)과 [개발 기획안](../../todo/AI_AGENT_DEVELOPMENT_PLAN.md)을 바탕으로 작성했다. 기준 커밋은 OS ec68005, Office 0f8c554, ERP 34488e0, Members ad11524, Browser 7f57f36, saenuree3 0d843ce다. 소스 경로는 해당 저장소 루트 기준이다.

필드 모양과 허용값은 JSON Schema를 따른다. 권한, 대상 일치, 합계, 실행 결과의 의미는 본문의 추가 조건을 모두 충족해야 한다. 둘이 충돌하면 해당 도구를 비활성화하고 함께 수정한다. 버전은 정확히 일치해야 한다. 0.x 단계에서 호환되지 않는 변경은 부버전을 올리고 이전 예제와 이전 방법을 기록한다. 문구 정정은 계약 버전을 유지한다.
