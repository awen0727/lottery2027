@echo off
chcp 65001 >nul
start "" msedge --new-window --start-fullscreen --app="__STAGE__"
if errorlevel 1 start "" "__STAGE__"
echo.
echo 抽獎畫面已開啟。按 Alt+Tab 切回簡報，按 Alt+F4 關閉抽獎畫面。
echo.
pause
