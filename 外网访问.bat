@echo off
chcp 936 >nul
cd /d "%~dp0"
title LabNote · 外网访问

echo.
echo ================================================
echo   LabNote · 临时外网地址
echo ================================================
echo.

rem 1) 服务在跑吗？
netstat -ano | findstr /C:":8765 " | findstr /C:"LISTENING" >nul
if errorlevel 1 (
  echo [提示] 8765 端口没在监听，先把 run.bat（正式）或 演示模式.bat（演示）打开一个窗口跑起来。
  echo        然后重新双击本文件。
  echo.
  pause
  exit /b 1
)

rem 2) 找 cloudflared：先用当前目录，再找 .run\bin
set "CF=cloudflared.exe"
if exist "%CF%" goto run
if exist ".run\bin\cloudflared.exe" (
  set "CF=.run\bin\cloudflared.exe"
  goto run
)

echo [首次运行] 正在下载 cloudflared（约 53 MB，只需一次）...
powershell -NoProfile -Command "Invoke-WebRequest 'https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe' -OutFile 'cloudflared.exe' -UseBasicParsing"
if not exist "cloudflared.exe" (
  echo 下载失败。可以手动下载后放到本目录，或改用文档里的 SSH 备用方案。
  pause
  exit /b 1
)
set "CF=cloudflared.exe"

:run
echo 正在建立隧道，等几秒...
echo.
echo 出现 https://xxxxx.trycloudflare.com 就是你的公网地址：
echo   - 手机用 4G/5G 打开它就能登录
echo   - 每次重开地址都会变
echo   - 关掉这个窗口 = 外网立即下线（本机局域网不受影响）
echo.
"%CF%" tunnel --url http://127.0.0.1:8765 --no-autoupdate
echo.
echo 隧道已关闭。
pause
