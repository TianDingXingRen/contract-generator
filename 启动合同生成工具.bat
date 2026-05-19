@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动合同生成工具...
start http://127.0.0.1:5000
python app.py
pause
