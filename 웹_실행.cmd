@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 규제심사 도우미(웹)를 이 PC에서 켭니다. 이 창을 닫으면 꺼집니다.
start "" http://localhost:3000
node scripts\local-server.js
pause
