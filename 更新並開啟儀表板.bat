@echo off
chcp 65001 >nul
echo ============================================================
echo   台股強勢族群 / 外資投信 / 權證分點 / 集保大戶 全自動更新啟動器
echo ============================================================
echo.
echo [1/4] 更新大盤強勢族群與 CCL 四維選股...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\run_pipeline.ps1"
echo.
echo [2/4] 更新外資與投信當日買賣及連三日連買賣前 10 名...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\update_institutional.ps1"
echo.
echo [3/4] 更新每日權證買賣前 10 名與券商分點...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\update_warrants.ps1"
echo.
echo [4/4] 更新每週集保大戶增減前 10 名...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\update_whales.ps1"
echo.
echo 正在開啟互動式選股儀表板...
start "" "%~dp0dashboard\index.html"
echo 全部更新完成！
pause
