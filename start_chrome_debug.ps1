# Steam 크롤러 실행 전에 이 스크립트를 먼저 실행하세요

Write-Host "Chrome을 디버깅 모드로 실행합니다..." -ForegroundColor Green
Write-Host ""

# Chrome 실행 (디버깅 포트 9222번 열기)
& "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="C:\chrome_debug_profile"
