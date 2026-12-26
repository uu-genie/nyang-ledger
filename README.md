# 냥냥 가계부 (Nyang Ledger)

아이폰 홈 화면에서 **상단 Google Apps Script 배너 없이 풀스크린 PWA**로 사용하는 개인용 가계부입니다.  
프론트엔드는 **GitHub Pages**로 호스팅하고, 데이터 저장 및 결제 알림 OCR 파싱은 **Google Sheets + Apps Script (`clasp`)**로 운영합니다.

## 파일 구조

- `index.html` — GitHub Pages용 풀스크린 아이폰 PWA (`fetch`로 Apps Script 연동, `google.script.run` 폴백 지원)
- `manifest.json`, `sw.js`, `icons/`, `cats/` — PWA 매니페스트, 서비스 워커, 검정 페르시안 고양이 일러스트 및 홈 화면 아이콘
- `gas/Code.gs` — Google Apps Script 백엔드 (`doGet`, `doPost`, `parsePaymentTextServer`, 광고 필터, `Rules` 단골 학습)
- `gas/appsscript.json` — Apps Script 프로젝트 매니페스트 (`Asia/Seoul`, 공개 웹 앱 설정)
- `gas/Index.html` — Apps Script 직접 접속 폴백용 동기화 파일
- `tests/parser.test.js` — 카드/은행 알림 파서 단위 테스트 (`npm test`)
- `scripts/deploy-gas.sh` — 테스트 실행 → `clasp push` → **기존 웹 앱 URL 유지 재배포** 스크립트

## 1. 아이폰 홈 화면에 풀스크린 앱으로 추가

1. GitHub Pages URL (`https://uu-genie.github.io/nyang-ledger/`)을 아이폰 **Safari**에서 엽니다.
2. 하단 **공유** 버튼 → **홈 화면에 추가**를 탭합니다.
3. 홈 화면 아이콘으로 실행하면 Apps Script 상단 배너 없이 풀스크린 앱처럼 동작하며, 백그라운드에서 돌아올 때마다 구글 시트와 자동 동기화됩니다.

## 2. `clasp` 최초 1회 연결 (Apps Script 터미널 자동 배포)

1. Google Apps Script API 활성화: https://script.google.com/home/usersettings 에서 **Google Apps Script API**를 `사용`으로 켭니다.
2. 현재 운영 중인 구글 시트 → **확장 프로그램 → Apps Script → 프로젝트 설정(톱니바퀴)**에서 **스크립트 ID**를 복사합니다.
3. 로컬 설정 파일 생성:
   ```bash
   cp .clasp.json.example .clasp.json
   # .clasp.json 안의 YOUR_APPS_SCRIPT_ID_HERE 를 복사한 스크립트 ID로 교체
   ```
4. Google 계정 로그인 (최초 1회):
   ```bash
   npm run gas:login
   ```
5. 이후 배포는 한 줄로 완료됩니다 (기존 웹 앱 URL 유지):
   ```bash
   npm run gas:deploy
   ```

## 3. 카드/은행 알림 파서 수정 & 배포 워크플로우

1. `tests/parser.test.js`에 새 카드/은행 알림 OCR 텍스트 샘플 테스트 추가
2. `gas/Code.gs`의 `parsePaymentTextServer` / `isNoise` 수정
3. `npm test`로 기존 케이스 회귀 없이 통과 확인
4. `npm run gas:deploy`로 즉시 배포
