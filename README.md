KAIST International Relations Team meeting poll front-end (static page). Data is served by a Google Apps Script web app.

## 투표 앱 (`/vote/`)

찬반·순위 투표와 실시간 집계. 일정조사 앱(`index.html`)과 파일·백엔드를 공유하지 않음.

- 주소: `https://jungillee-maker.github.io/meeting-poll/vote/`
- 백엔드: `vote/apps-script/Code.gs` (별도 Apps Script 웹 앱, 데이터는 새 구글 시트에 저장)
- 설치: Code.gs 붙여 넣기 → `setup` 실행(관리자 키 로그 확인) → 웹 앱 배포(실행: 나, 액세스: 모든 사용자) → `vote/index.html`의 `API` 상수에 /exec URL 입력
- 관리자: `/vote/?admin=관리자키` · 투표자: `/vote/?v=투표ID` · 전광판: `/vote/?v=투표ID&screen=1`
