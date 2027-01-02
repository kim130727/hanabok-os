# 하나복 OS 향후 개발

[기술 문서](../docs/README.md) · [저장소 안내](../README.md)

## 전환과 실증

- [ ] 통합 Firebase 전환 계획을 [테넌트 선택 코드](../src/tenant/TenantContext.tsx)와 대조한다. 교회 전환 후 이전 교회 데이터에 접근할 수 없는지 시험한다.
- [ ] 관리자센터는 [기존 화면](../src/admin/)과 [API](../functions/api/admin/)를 먼저 확인한다. 초대·권한 변경·결재선 설정의 미구현 범위와 거부 사례를 기록한다.
- [ ] AI 도구는 [제안 규격](../docs/agent/00_OVERVIEW.md)과 개발 순서에 따라 합성 DOCX로 먼저 검증한다. 제품별 수동 업무와 도구 활성화 상태를 분리한다.

## 관련 계획

- [12. 개발 순서와 배포 기준](12_DEVELOPMENT_ROADMAP.md)
- [하나복 AI 에이전트 개발 기획안](AI_AGENT_DEVELOPMENT_PLAN.md)
- [하나복 OS 통합형 Firebase 전환 계획](FIREBASE_UNIFICATION_PLAN.md)
- [하나복 OS 통합형 관리자센터 설계안](OS_ADMIN_PROPOSAL.md)
