@echo off
chcp 65001 >nul
setlocal
title 抽獎簡報
set "DIR=%LOCALAPPDATA%\LotteryPptAddin"
if not exist "%~dp0data\manifest.xml" goto nofile
if not exist "%~dp0抽獎簡報.pptx" goto nofile
:check
tasklist /fi "imagename eq POWERPNT.EXE" 2>nul | find /i "POWERPNT.EXE" >nul
if errorlevel 1 goto ready
echo.
echo 請先存檔並關閉所有 PowerPoint 視窗，再按任意鍵繼續。
pause >nul
goto check
:ready
if not exist "%DIR%" mkdir "%DIR%"
copy /y "%~dp0data\manifest.xml" "%DIR%\manifest.xml" >nul || goto fail
reg add "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "__ID__" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul || goto fail
start "" "%~dp0抽獎簡報.pptx"
echo.
echo 簡報開啟中。
echo.
echo   1. 上方如果出現黃色列，請按「啟用編輯」。
echo   2. 看到抽獎畫面後，按 F5 開始放映。
echo.
echo 如果看不到抽獎畫面，請改用「2 備援 只開抽獎畫面.bat」。
echo.
pause
exit /b 0
:nofile
echo.
echo 請先在 zip 檔上按右鍵，選「解壓縮全部」，再點兩下這個檔案。
echo.
pause
exit /b 1
:fail
echo.
echo 設定失敗，請改用「2 備援 只開抽獎畫面.bat」。
echo.
pause
exit /b 1
