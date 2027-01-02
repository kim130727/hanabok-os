# 07. Office 연동

근거 파일은 hanabok-office의 src/adapters/office/templateBinder.ts, commandAdapter.ts, commandRouting.ts 및 src/index.ts다. [기능 대조표](../OFFICE_AGENT_FEATURE_AUDIT.csv)의 ID는 설계 추적에 사용한다. 3,000개 항목을 도구로 자동 등록하지 않는다.

| 도구 | 변환과 검증 | 성공 조건 |
|---|---|---|
| office.preview_fields | templateId와 templateVersion으로 승인된 DOCX 정의를 찾는다. fields 배열을 중복 검사한 뒤 dataJson으로 변환한다. | 필수 바인딩과 형식이 유효하고 previewId와 명시한 필드 수가 반환된다. |
| office.build_copy | previewId로 검토한 정의와 값을 조회한다. title을 documentTitle로 사용한다. | 탭 메모리에 생성한 DOCX 바이트를 재개봉하고 대상 값이 맞을 때 artifactId와 실제 바이트 수를 반환한다. |

OS가 schemaJson, bindingsJson, templateName, churchName, docType을 채운다. 사용자 입력에서 시스템 필드나 임의 속성을 병합하지 않는다. prepareTemplateBindings로 필수값·대상 중복·형식 검사를 수행한다. 명시한 필드와 기본값은 검토 화면에서 구분한다. 입력 또는 버전 변경 시 새 미리보기가 필요하다.

buildBoundOfficeBinary는 정의로 새 문서를 합성한다. 임의의 기존 DOCX 파일을 읽어 모든 서식을 복제한다고 가정하지 않는다. 원본 열기·수정·자동 저장 경로에서 분리하고 uploadDocument와 saveDocumentBytes를 호출하지 않는다. 테스트에서는 생성 전후 저장소 쓰기 0회, 원본 바이트 불변, 입력 문자열 재확인을 검사한다.

추후 열린 문서 편집에는 getSelection, canExecute와 활성 탭·버전 검사를 적용한다. HWP/HWPX는 별도 엔진으로 검증한다. PPTX는 CORE-229 모듈 로딩 오류를 해소하고 자리표시자를 재검증할 때까지 보류한다.

## H-06C · 합성 DOCX 구현 경계

[OfficeSession](../../src/agent/officeSession.ts)은 기존 BusinessExecutor에 두 제품 함수를 연결한다. 호스트는 현재 교회와 문서 열람권을 확인한 정의만 제공하고 활성 문서에 양식 ID·버전·탭을 연결한다. 검토·생성에는 각각 office.read, office.edit가 필요하다. 사본도 원본 열람권을 다시 확인한다. 배포 catalog 기본값은 그대로 비활성이다.

[검토 화면](../../src/agent/OfficeReview.tsx)은 호스트의 viewKey가 바뀌면 입력 상태를 폐기한다. 호스트는 교회·사용자·세션·권한·탭 전환 시 해당 키와 인증 epoch를 갱신한다. 사용자 값은 허용된 키로만 dataJson에 넣는다. prepareTemplateBindings가 만든 보고서에서 명시한 항목만 fieldCount로 센다. 검토 참조 한 개와 임시 사본 한 개를 유지하며 수정·재검토·만료·화면 종료 시 폐기한다. 시험용 유효기간은 60초다.

buildBoundOfficeBinary로 합성한 후 [재개봉 검사](../../src/agent/verifyCopy.ts)에서 기존 inspectOoxmlPackage의 ZIP·XML·관계 검사와 본문 제목, 표의 대상명, 실제 콘텐츠 컨트롤의 태그별 문자열 대조를 통과해야 임시 ID를 반환한다. 사본은 복사된 바이트로만 읽을 수 있다. 임의 서식 복제, 원본 편집, 업로드, 다운로드, 자동 저장 및 다른 문서 형식은 포함하지 않는다.

로컬 Vite에서 [합성 시험 페이지](../../tests/office-review.html)를 열어 확인한다. 이 페이지는 개발 모드의 루프백 주소에서만 실행한다. 일반 OS 셸에 도구를 활성화하지 않았다. [시험 기록](11_TEST_STRATEGY.md)을 참조한다.
