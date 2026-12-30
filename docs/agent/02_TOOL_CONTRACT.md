# 02. AI Tool 등록 계약

[도구 스키마](schemas/tool.schema.json)는 등록 항목 한 개를 검사한다. [등록 예제](examples/catalog.json)는 항목 배열이다. 같은 name과 version 쌍은 한 번만 등록한다. 등록 설정은 신뢰하는 배포 코드에서 읽는다.

| name | 실행 | 권한 | 허용 효과 | 기능 근거 |
|---|---|---|---|---|
| office.preview_fields | web | office.read | 검토용 필드 계산 | CORE-222, CORE-228 |
| office.build_copy | web | office.edit | 임시 DOCX 생성 | DOCX-221, CORE-228 |
| erp.preview_expense | web | erp.draft | 미저장 양식 계산 | ErpWorkspace |
| members.inspect_import | server | members.import | 임시 배치 검사 | stageImport |
| members.apply_import | server | members.import | 선택한 행 등록 | applyImport 확장 필요 |

owner는 업무 규칙 소유 제품이고 runtime은 실행 위치다. effect의 preview는 운영 자료 불변, local은 탭 메모리 사본, write는 영구 변경이다. requiresConfirmation은 변경 실행 전 확인 의무다. enabled가 참이어도 현재 교회 정책, 사용자 권한, 실행 위치, 제품 지원 상태를 모두 검사한다.

**모델에 제공할 정보**는 허용된 도구명, 목적, 관련 입력 스키마뿐이다. 모델은 input 후보와 도구명을 제안한다. write 도구는 자동 실행 목록에서 제외하고 등록 요청을 검토 화면으로 보낸다. 호스트가 신뢰 필드를 추가해야 완전한 명령이 된다. 임의의 URL, SQL, 파일 경로, 편집기 명령 ID를 전달하는 범용 도구는 등록하지 않는다.

추가 도구는 제품의 기존 함수, 입력·결과, 권한, 실패 사례, 테스트를 연결한다. catalog와 네 가지 스키마 중 영향받는 항목을 함께 변경한다. 명세 ID만으로 실행 가능하다고 판정하지 않는다.
