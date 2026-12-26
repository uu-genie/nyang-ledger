# 냥냥 가계부 — Antigravity 프로젝트 인수인계서

이 폴더를 **Google Antigravity**에서 열면 지금까지 만든 **냥냥 가계부(iPhone PWA + Google Sheets + Apps Script)** 작업을 바로 이어서 진행할 수 있습니다.

## 1. 프로젝트 개요 & 사용자 요구사항
- **목표:** 아이폰에서 진짜 앱처럼 쓰는 개인용 가계부 (**냥냥 가계부**)
- **디자인 컨셉:** 따뜻한 크림 + 에스프레소 브라운 톤의 아기자기한 일러스트 UI (토스 스타일 아님)
- **캐릭터:** 카테고리별 **검정색 페르시안 고양이** 일러스트 9종 (`cats/` 폴더 및 `Index.html` 내부 base64 포함)
  - 카테고리: `식비`, `카페`, `병원·의료`, `쇼핑`, `편의점·마트`, `교통`, `구독·통신`, `급여·수입`, `기타`
- **필수 제약사항:**
  - **Gemini API 사용 안 함** (사용자가 직접 카테고리 정리 + `Rules` 시트 기반 단골 자동 기억 + 광고 문자 필터링만 사용)
  - 언어: 한국어

## 2. 현재 운영 중인 백엔드 & 구글 시트 정보
- **현재 연결된 Google Apps Script 웹 앱 URL:**
  `https://script.google.com/macros/s/AKfycbwbdCsZjVf6fAByeAox3QvDR-hirjl9UNFcPIeDLkZJn92g8KZHIJrZBEdyxY8kmL4I/exec`
- **Apps Script 파일 구성:** `Code.gs` (최신 v4 반영), `Index.html` (대문자 `I` 필수)
- **Google Sheets 탭 구조:**
  - `Transactions`: `['id', 'date', 'time', 'type', 'amount', 'merchant', 'category', 'method', 'source', 'memo']`
  - `Settings`: `['key', 'value']` (기본 `budget`: `1500000`)
  - `Rules`: `['merchantKeyword', 'category', 'updatedAt']` (`updateTx` 시 자동 학습)
- **아이폰 단축어(`가계부 캡쳐`, 뒷면 이중 탭 OCR) 요청 규격:**
  - Method: `POST`, Body: `JSON`
  - `{ "action": "ingest", "source": "ocr", "rawText": "<추출한 텍스트>" }`

## 3. 포함된 파일
- `Code.gs` — 최신 v4 백엔드 (광고 필터, `Rules` 단골 자동 기억, 신한카드 상세/타임라인/알림톡 및 iM뱅크 잠금화면 OCR 파서 포함)
- `Index.html` — 검정 페르시안 고양이 일러스트 9종이 내장된 프론트엔드 (`google.script.run` 연동 버전)
- `manifest.json` — PWA 매니페스트
- `cats/` — 검정 페르시안 고양이 원본 리사이즈 이미지 9장 (`hero.jpg`를 홈 화면 아이콘으로 사용 가능)

## 4. Antigravity에서 이어서 하면 좋은 작업
1. **GitHub Pages로 프론트엔드 분리 배포 (상단 Apps Script 배너 제거 & 진짜 앱처럼 쓰기):**
   - `Index.html`의 `google.script.run` 호출을 `fetch(APPS_SCRIPT_URL)` 방식으로 전환 (GET `?action=list`, POST `add`/`update`/`delete`/`setBudget`)
   - `cats/hero.jpg`를 `apple-touch-icon` 및 `manifest.json` 아이콘으로 연결
   - GitHub 저장소에 push 후 GitHub Pages 활성화 → 아이폰 Safari에서 `홈 화면에 추가` 시 배너 없는 풀스크린 PWA 완성
2. **Apps Script 자동 배포 (`clasp`):**
   - `npm i -g @google/clasp` → `clasp login` 후 `Code.gs` 수정 시 터미널에서 바로 `clasp push && clasp deploy`로 배포 자동화
3. **결제 알림 파서(`parsePaymentTextServer`) 고도화:**
   - 사용자가 자주 쓰는 카드/은행 알림 샘플을 테스트 코드로 묶어 관리
   - 제외 단어(`Noise` 시트)를 구글 시트에서 바로 편집할 수 있게 확장 가능
