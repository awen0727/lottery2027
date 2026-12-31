@echo off
chcp 65001 >nul
reg delete "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v "__ID__" /f >nul 2>&1
del /q "%LOCALAPPDATA%\LotteryPptAddin\manifest.xml" >nul 2>&1
rmdir "%LOCALAPPDATA%\LotteryPptAddin" >nul 2>&1
echo 已從這台電腦移除抽獎設定。
pause
