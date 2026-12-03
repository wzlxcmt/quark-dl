@echo off
chcp 936 >nul
setlocal
cd /d "%~dp0"
rem ��΢��/QQ �յ��� zip ��ѹ������������� Internet����ǣ��Ƚ������ñ� SmartScreen ��
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue" >nul 2>&1
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0quark-one.ps1" %*
exit /b %ERRORLEVEL%