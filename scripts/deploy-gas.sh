#!/usr/bin/env bash
# Apps Script 서버(apps-script/)를 올리고, 웹 앱을 같은 주소로 새 버전 배포한다.
# 이 PC의 clasp 로그인(~/.clasprc.json)을 쓴다. 로그인 정보는 저장소에 올리지 않는다.
set -euo pipefail
cd "$(dirname "$0")/.."
DEPLOYMENT_ID="AKfycbzZD516j0LlTC5l7I9rmKpM0g0sL3E947upq_S3yXLEJdE8XwL0shWPwSvWqgPW_6re" # index.html API_URL과 같은 배포
desc="auto $(git log -1 --format='%h %s' | cut -c1-80)"
echo "[서버 배포] 코드 올리는 중…"
clasp push -f
echo "[서버 배포] 새 버전으로 배포 중… ($desc)"
clasp update-deployment "$DEPLOYMENT_ID" -d "$desc"
echo "[서버 배포] 완료"
