@echo off
chcp 65001 >nul
setlocal
set "ID=60dad8f4-e36c-4b95-a3b8-7203650be6c7"
set "DIR=%LOCALAPPDATA%\LotteryPptAddin"
if not exist "%~dp0manifest.xml" goto nofile
if not exist "%DIR%" mkdir "%DIR%"
copy /y "%~dp0manifest.xml" "%DIR%\manifest.xml" >nul || goto fail
reg add "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "%ID%" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul || goto fail
echo.
echo 安裝完成。
echo 請先關閉所有 PowerPoint 視窗，再開啟「抽獎投影片.pptx」。
echo.
pause
exit /b 0
:nofile
echo.
echo 找不到 manifest.xml，請先把整個 zip 解壓縮，再執行安裝。
echo.
pause
exit /b 1
:fail
echo.
echo 安裝失敗，請把這個畫面拍下來。
echo.
pause
exit /b 1
