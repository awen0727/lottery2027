@echo off
chcp 65001 >nul
setlocal
reg delete "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "60dad8f4-e36c-4b95-a3b8-7203650be6c7" /f >nul 2>&1
del /q "%LOCALAPPDATA%\LotteryPptAddin\manifest.xml" >nul 2>&1
rmdir "%LOCALAPPDATA%\LotteryPptAddin" >nul 2>&1
echo 已移除抽獎增益集。
pause
