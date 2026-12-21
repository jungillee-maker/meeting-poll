KAIST International Relations Team meeting poll front-end (static page). Data is served by a Google Apps Script web app.

## 투표 앱 (`/vote/`)

찬반·순위 투표와 실시간 집계. 일정조사 앱과 같은 구조(중앙 서버 + 부서 신청·승인 + 부서별 주최자). 일정조사 앱(`index.html`)과 파일·백엔드는 공유하지 않음.

- 백엔드: `vote/apps-script/Code.gs` (Apps Script 웹 앱). 중앙 서버 URL은 `vote/index.html`의 `CENTRAL` 상수
- 중앙 관리자: `/vote/?admin=관리자키` (투표 + 주최자 관리 + 부서 관리)
- 부서 신청: `/vote/?apply=1` → 중앙 관리자 승인
  - 간편형: 승인 즉시 부서 전용 시트 생성, 관리자 주소 `/vote/?d=부서코드&admin=키` 메일 발송
  - 설치형: 부서 계정에 Code.gs 설치·배포 → 중앙 관리자가 웹 앱 주소 등록 → `?d=부서코드`가 부서 서버로 연결
- 주최자: 부서 관리자가 직원을 추가하면 개인 관리 주소 발급. 주최자는 자기 투표만, 부서 관리자는 부서 전체 투표를 관리
- 투표자: `/vote/?d=부서코드&v=투표ID` · 전광판: `&screen=1`
