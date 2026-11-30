@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PLANNER_PORT=8766"
set "PLANNER_URL=http://127.0.0.1:%PLANNER_PORT%/planner.html"
set "PLANNER_PING=http://127.0.0.1:%PLANNER_PORT%/api/ping"

echo ============================================================
echo   TikTok Monthly Content Planner (7 Omni x 16 Styles)
echo ============================================================
echo.

powershell -NoProfile -Command "try { $r = Invoke-WebRequest -UseBasicParsing -Uri '%PLANNER_PING%' -TimeoutSec 2; if ($r.StatusCode -eq 200 -and $r.Content -match 'ok') { exit 0 } else { exit 1 } } catch { exit 1 }"
if %errorlevel%==0 (
    echo [OK] Planner server already running on %PLANNER_URL%
) else (
    echo [+] Starting Planner Server on port %PLANNER_PORT%...
    start "TikTok Monthly Planner Server" cmd /k "chcp 65001 >nul && cd /d ""%~dp0"" && python planner_server.py --port %PLANNER_PORT%"
    powershell -NoProfile -Command "for ($i = 0; $i -lt 20; $i++) { try { $r = Invoke-WebRequest -UseBasicParsing -Uri '%PLANNER_PING%' -TimeoutSec 1; if ($r.StatusCode -eq 200 -and $r.Content -match 'ok') { exit 0 } } catch {}; Start-Sleep -Milliseconds 500 }; exit 1"
)

echo [+] Opening Planner Console in browser...
start "" "%PLANNER_URL%"
exit /b 0
