#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT_DIR"

DEFAULT_DEPLOYMENT_ID="AKfycbwbdCsZjVf6fAByeAox3QvDR-hirjl9UNFcPIeDLkZJn92g8KZHIJrZBEdyxY8kmL4I"
DEPLOYMENT_ID="${1:-${GAS_DEPLOYMENT_ID:-}}"
DESCRIPTION="${2:-Update parser & backend ($(date '+%Y-%m-%d %H:%M'))}"

if [ -z "$DEPLOYMENT_ID" ] && [ -f ".clasp-deployment-id" ]; then
  DEPLOYMENT_ID="$(tr -d '[:space:]' < .clasp-deployment-id)"
fi
if [ -z "$DEPLOYMENT_ID" ]; then
  DEPLOYMENT_ID="$DEFAULT_DEPLOYMENT_ID"
fi

if [ ! -f ".clasp.json" ]; then
  echo "❌ .clasp.json 파일이 없습니다."
  echo "   1) Apps Script 편집기 > 프로젝트 설정 > 스크립트 ID 복사"
  echo "   2) cp .clasp.json.example .clasp.json 후 scriptId 입력"
  echo "   3) npm run gas:login 으로 Google 계정 로그인"
  exit 1
fi

echo "1/4) 파서 단위 테스트 실행..."
npm test

echo "2/4) gas/Index.html 동기화..."
cp index.html gas/Index.html

echo "3/4) Apps Script 코드 푸시 (clasp push)..."
npx clasp push --force

echo "4/4) 기존 웹 앱 배포 업데이트 (URL 유지): $DEPLOYMENT_ID"
npx clasp deploy -i "$DEPLOYMENT_ID" -d "$DESCRIPTION"

echo "✅ 배포 완료! 기존 웹 앱 URL과 아이폰 단축어 그대로 사용 가능합니다."
