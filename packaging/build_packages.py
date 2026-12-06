"""Build LabNote Windows/Linux packages.

Run with the bundled Python:
  python packaging/build_packages.py

Outputs:
  dist/LabNote-Windows-x64.zip     (portable, embedded Python)
  dist/LabNote-Windows-x64-Setup.exe  (one-click self-extracting installer)
  dist/LabNote-Linux-x64.tar.gz    (requires system python3 >= 3.9)
"""

import os
import shutil
import subprocess
import sys
import urllib.request
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIST = os.path.join(ROOT, "dist")
CACHE = os.path.join(ROOT, ".run", "pkg")
APP_FILES = ["app.py", "docparse.py", "pptxgen.py", "README.md", "LICENSE",
             "version.json", "install-ocr.bat"]
APP_DIRS = ["static"]
PY_VER = "3.12.10"
PY_URL = "https://www.python.org/ftp/python/%s/python-%s-embed-amd64.zip" % (PY_VER, PY_VER)
PY_ZIP = os.path.join(CACHE, "python-embed.zip")

WINDOWS_START = """@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo   LabNote 本地实验工作台
echo   数据保存在本目录 data 文件夹；关闭此窗口即停止服务。
echo.
"%~dp0python.exe" app.py --open
if errorlevel 1 pause
"""

LINUX_START = """#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
echo "LabNote 本地实验工作台"
echo "数据保存在当前目录 data/ 文件夹；按 Ctrl+C 停止服务。"
exec python3 app.py --open "$@"
"""


def sh(cmd):
    print("+", cmd)
    subprocess.run(cmd, shell=True, check=True)


def ensure_py():
    os.makedirs(CACHE, exist_ok=True)
    if not os.path.exists(PY_ZIP):
        print("downloading", PY_URL)
        urllib.request.urlretrieve(PY_URL, PY_ZIP)


def copy_app(dst):
    if os.path.isdir(dst):
        shutil.rmtree(dst)
    os.makedirs(dst)
    for name in APP_FILES:
        src = os.path.join(ROOT, name)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(dst, name))
    for name in APP_DIRS:
        src = os.path.join(ROOT, name)
        if os.path.isdir(src):
            shutil.copytree(src, os.path.join(dst, name))
    os.makedirs(os.path.join(dst, "data"), exist_ok=True)


def write_text(path, text, encoding="utf-8"):
    with open(path, "wb") as f:
        f.write(text.replace("\n", "\r\n").encode(encoding))


def build_windows():
    ensure_py()
    portable = os.path.join(DIST, "LabNote-Windows-x64")
    copy_app(portable)
    # 解压内置 Python 运行时
    with zipfile.ZipFile(PY_ZIP) as z:
        z.extractall(portable)
    # 内置发行版需要把当前目录加入 sys.path（通常 . 已包含，这里显式补上）
    for name in os.listdir(portable):
        if name.endswith("._pth"):
            p = os.path.join(portable, name)
            lines = [l.rstrip("\n") for l in open(p, encoding="utf-8")]
            if "." not in lines:
                lines.append(".")
            open(p, "w", encoding="utf-8", newline="\n").write("\n".join(lines) + "\n")
    write_text(os.path.join(portable, "start-labnote.bat"), WINDOWS_START, "gbk")
    write_text(os.path.join(portable, "demo-labnote.bat"), """@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "LABNOTE_DB=%~dp0data\\demo.db"
"%~dp0python.exe" app.py --demo --open
if errorlevel 1 pause
""", "gbk")
    write_text(os.path.join(portable, "安装说明.txt"), """LabNote Windows 使用说明

1. 双击 start-labnote.bat 启动。
2. 第一次启动会在命令行询问：创建第一个账号（导师或学生二选一）、邮箱、显示名、密码。
3. 启动后浏览器会自动打开 http://127.0.0.1:8765；关闭命令窗口即停止服务。
4. 数据保存在本目录 data 文件夹，备份时整体复制该文件夹即可。
5. 学生用邮箱注册需要先在「设置 → 服务器级设置」配置发件邮箱（QQ/163 授权码）。
6. 忘记密码：登录页点「忘记密码」，用已验证邮箱找回；未验证邮箱请用命令行
   python.exe app.py --reset-password 邮箱
7. 演示数据：双击 demo-labnote.bat，或命令行 python.exe app.py --demo；
   账号 demo-pi / demo-stu1 / demo-stu2，密码 labnote。
""", "utf-8")
    zip_path = os.path.join(DIST, "LabNote-Windows-x64.zip")
    if os.path.exists(zip_path):
        os.remove(zip_path)
    shutil.make_archive(zip_path[:-4], "zip", DIST, "LabNote-Windows-x64")
    print("built", zip_path)

    # 一键安装包：自解压 EXE + payload.zip + install.bat
    # IExpress 对中文路径不友好，先在纯 ASCII 临时目录生成，再复制回 dist
    staging = r"C:\LabNoteBuild"
    if os.path.isdir(staging):
        shutil.rmtree(staging)
    os.makedirs(staging)
    payload_zip = os.path.join(staging, "payload.zip")
    shutil.make_archive(payload_zip[:-4], "zip", portable)
    write_text(os.path.join(staging, "install.bat"), """@echo off
chcp 65001 >nul
set "DEST=%LOCALAPPDATA%\\LabNote"
echo.
echo   正在安装 LabNote 到：
echo   %DEST%
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive -LiteralPath '%~dp0payload.zip' -DestinationPath $env:LOCALAPPDATA\\LabNote -Force"
if errorlevel 1 goto fail
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws=New-Object -ComObject WScript.Shell; $p=[IO.Path]::Combine($env:LOCALAPPDATA,'LabNote','start-labnote.bat'); $s=$ws.CreateShortcut([IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'LabNote.lnk')); $s.TargetPath=$p; $s.WorkingDirectory=[IO.Path]::GetDirectoryName($p); $s.Save()"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws=New-Object -ComObject WScript.Shell; $p=[IO.Path]::Combine($env:LOCALAPPDATA,'LabNote','demo-labnote.bat'); $s=$ws.CreateShortcut([IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'LabNote 演示模式.lnk')); $s.TargetPath=$p; $s.WorkingDirectory=[IO.Path]::GetDirectoryName($p); $s.Save()"
start "" "%DEST%\\start-labnote.bat"
exit /b 0
:fail
echo 安装失败，请把本窗口截图反馈给开发者。
pause
""", "gbk")
    sed = os.path.join(staging, "package.sed")
    target = os.path.join(staging, "LabNote-Windows-x64-Setup.exe")
    sed_text = """[Version]
Class=IEXPRESS
SEDVersion=3
[Options]
PackagePurpose=InstallApp
ShowInstallProgramWindow=0
HideExtractAnimation=1
UseLongFileName=1
InsideCompressed=0
CAB_FixedSize=0
CAB_ResvCodeSigning=0
RebootMode=N
InstallPrompt=
DisplayLicense=
FinishMessage=
TargetName=%s
FriendlyName=LabNote
AppLaunched=install.bat
PostInstallCmd=<None>
AdminQuietInstCmd=
UserQuietInstCmd=
SourceFiles=SourceFiles
[Strings]
FILE0=payload.zip
FILE1=install.bat
[SourceFiles]
SourceFiles0=%s
[SourceFiles0]
%%FILE0%%=
%%FILE1%%=
""" % (target, staging)
    write_text(sed, sed_text, "gbk")
    print("building installer via IExpress ...")
    # IExpress 有时返回 1（内部 CAB 清理告警），但会正常产出 exe；以文件是否稳定为准
    subprocess.run('iexpress /N /Q "%s"' % sed, shell=True, check=False)
    import time as _time
    for _ in range(60):
        if os.path.exists(target) and os.path.getsize(target) > 1_000_000:
            _time.sleep(0.5)
            break
        _time.sleep(0.5)
    if os.path.exists(target):
        final = os.path.join(DIST, "LabNote-Windows-x64-Setup.exe")
        shutil.copy2(target, final)
        print("built", final)
    else:
        print("IExpress did not produce", target)


def build_linux():
    portable = os.path.join(DIST, "LabNote-Linux-x64")
    copy_app(portable)
    launch = os.path.join(portable, "start-labnote.sh")
    write_text(launch, LINUX_START, "utf-8")
    os.chmod(launch, 0o755)
    write_text(os.path.join(portable, "README-Linux.txt"), """LabNote Linux 使用说明

要求：Python 3.9 及以上（Ubuntu 22.04+ 自带）。
启动：
  cd LabNote-Linux-x64
  ./start-labnote.sh
浏览器打开 http://127.0.0.1:8765；数据保存在当前目录 data/。
学生邮箱注册需要先在「设置 → 服务器级设置」配置 SMTP 发件邮箱。
演示模式：python3 app.py --demo（demo-pi/demo-stu1/demo-stu2，密码 labnote）。
""", "utf-8")
    tar_path = os.path.join(DIST, "LabNote-Linux-x64.tar.gz")
    if os.path.exists(tar_path):
        os.remove(tar_path)
    sh('tar -czf "%s" -C "%s" LabNote-Linux-x64' % (tar_path, DIST))
    print("built", tar_path)


def main():
    os.makedirs(DIST, exist_ok=True)
    build_windows()
    build_linux()


if __name__ == "__main__":
    main()
