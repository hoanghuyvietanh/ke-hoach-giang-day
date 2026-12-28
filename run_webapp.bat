@echo off
chcp 65001 >nul
cd /d "%~dp0webapp"
echo Starting Ke Hoach Giang Day Web App on http://127.0.0.1:8080 ...
start "" "http://127.0.0.1:8080"
"C:\Users\admin\AppData\Local\Programs\Python\Python313\python.exe" server.py
pause
