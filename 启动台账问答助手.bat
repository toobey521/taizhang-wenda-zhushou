@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动"台账问答助手"… 浏览器将自动打开 http://127.0.0.1:8765
start "" http://127.0.0.1:8765
"C:\Users\Administrator\AppData\Local\Programs\Python\Python311\python.exe" app.py
pause
