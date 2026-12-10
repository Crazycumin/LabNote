@echo off
chcp 936 >nul
cd /d "%~dp0"
title LabNote · 演示模式

echo.
echo ================================================
echo   LabNote · 演示模式
echo ================================================
echo.
echo   数据：data\demo.db（独立演示库，不动 data\lab.db）
echo   账号：导师 demo-pi / labnote
echo         学生 demo-stu1 / labnote、demo-stu2 / labnote、demo-stu3 / labnote
echo   地址：本机 http://127.0.0.1:8765
echo         手机 http://本机局域网IP:8765（同一 WiFi）
echo.
echo   关掉这个窗口 = 服务停止。
echo   需要外网访问：另开一个窗口双击「外网访问.bat」。
echo.

if not exist "data" mkdir "data"
set "LABNOTE_DB=%~dp0data\demo.db"
set "LABNOTE_DEMO_MODE=1"

if exist "data\demo.db" (
  python app.py
) else (
  echo 首次运行：正在创建演示库...
  python app.py --demo
)
echo.
echo 服务已停止。按任意键关闭窗口。
pause >nul
