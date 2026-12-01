@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Dang khoi dong Phan mem Ho tro Nhap TKB K12Online...
start "" "http://localhost:4173"
node server.mjs
pause
