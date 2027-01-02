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

## H-02 · 2027-01-02

- [x] [0단계 기존 연결 보완](12_DEVELOPMENT_ROADMAP.md) 로컬 회귀 검증 완료. OS 원격 반영은 쓰기 권한 확보 후 진행한다.

## H-06A · 2027-01-02

- [x] [0단계](12_DEVELOPMENT_ROADMAP.md) 로컬 회귀 재확인. 이전 H-02 권한 대기 기록은 당시 상태이며 이번 변경은 독립 브랜치용이다.

## H-06B · 2027-01-02

- [x] [0단계 회귀와 1단계 공통 실행기](12_DEVELOPMENT_ROADMAP.md) 로컬·합성 검증. 운영 활성화 0개.
- [ ] [실제 제품 인수](AI_AGENT_DEVELOPMENT_PLAN.md)는 합성 DOCX부터 진행한다. 운영 서버와 외부 모델은 연결하지 않았다.
