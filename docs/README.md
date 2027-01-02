# 하나복 OS 기술 문서

[저장소 안내](../README.md) · [향후 개발](../todo/README.md)

[업무 셸](../src/shell/HanabokShell.tsx)이 Office·ERP·Members를 연결한다. 제품 수정 전 [동기화 이력](../src/modules/SYNC_MANIFEST.json)과 원본 리포를 대조한다. [교회별 독립 구성](../templates/church-firebase/ONBOARDING.md)과 [통합 구성](../templates/unified-firebase/SETUP.md)의 설정을 구분한다.

## 설계와 검증

- [하나복 OS 관리자센터 쉬운 안내서](ADMIN_GUIDE.md)
- [하나복 AI 에이전트 도입을 위한 6개 저장소 분석과 설계 결정](AI_AGENT_REPOSITORY_AUDIT.md)
- [하나복 공용 멀티테넌트 웹앱 아키텍처 명세서 (v2.0)](MULTITENANT_ARCHITECTURE.md)
- [하나복 OS 운영 모델 (로컬 무료 · 직접 연결 · 관리형 클라우드)](OPERATING_MODEL.md)

## AI 업무 도구 제안 규격

배포 여부는 제품별로 별도 확인한다.

- [하나복 공통 업무 API 및 AI Tool 기술명세서](agent/00_OVERVIEW.md)
- [01. 공통 업무 API의 실행 구조](agent/01_ARCHITECTURE.md)
- [02. AI Tool 등록 계약](agent/02_TOOL_CONTRACT.md)
- [03. 공통 업무 명령 API](agent/03_COMMAND_API.md)
- [04. MCP 연동 결정](agent/04_MCP_INTEGRATION.md)
- [05. 작업 순서와 복구](agent/05_AGENT_WORKFLOW.md)
- [06. 권한·승인·감사](agent/06_SECURITY_POLICY.md)
- [07. Office 연동](agent/07_OFFICE_INTEGRATION.md)
- [08. ERP 연동](agent/08_ERP_INTEGRATION.md)
- [09. Members 연동](agent/09_MEMBERS_INTEGRATION.md)
- [10. Browser 연동](agent/10_BROWSER_INTEGRATION.md)
- [11. 검증 계획](agent/11_TEST_STRATEGY.md)
