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
    icon_src = os.path.join(ROOT, "packaging", "installer", "labnote.ico")
    if os.path.exists(icon_src):
        shutil.copy2(icon_src, os.path.join(portable, "labnote.ico"))
    # 桌面启动器：隐藏控制台、打开浏览器；首次启动用内置设置窗口创建账号
    csc = r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    if not os.path.exists(csc):
        csc = r"C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
    launcher_src = os.path.join(ROOT, "packaging", "launcher", "LabNoteLauncher.cs")
    launcher_out = os.path.join(portable, "LabNote.exe")
    subprocess.run([csc, "/nologo", "/codepage:65001", "/target:winexe",
                    "/win32icon:" + icon_src, "/out:" + launcher_out,
                    "/r:System.Windows.Forms.dll", "/r:System.Drawing.dll", launcher_src], check=True)
    print("built", launcher_out)
    write_text(os.path.join(portable, "demo-labnote.bat"), """@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "LABNOTE_DB=%~dp0data\\demo.db"
"%~dp0python.exe" app.py --demo --open
if errorlevel 1 pause
""", "gbk")
    write_text(os.path.join(portable, "安装说明.txt"), """LabNote Windows 使用说明

1. 双击桌面快捷方式或 LabNote.exe 启动；程序会在后台运行，并自动打开浏览器。
2. 第一次启动会弹出「LabNote 首次设置」窗口：选择学生或导师、填写邮箱/显示名/密码。
3. 浏览器会自动打开；桌面启动器使用随机本机回环端口，不固定 8765，也不需要手动填端口。
4. 退出 LabNote：右键任务栏通知区的 LabNote 图标，选择“停止服务并退出”。
5. 数据保存在本目录 data 文件夹，备份时整体复制该文件夹即可。
6. 学生用邮箱注册需要先在「设置 → 服务器级设置」配置发件邮箱（QQ/163 授权码）。
7. 忘记密码：登录页点「忘记密码」，用已验证邮箱找回；未验证邮箱请用命令行
   python.exe app.py --reset-password 邮箱
8. 演示数据：双击 demo-labnote.bat，或命令行 python.exe app.py --demo；
   账号 demo-pi / demo-stu1 / demo-stu2 / demo-stu3，密码 labnote。
9. 如启动异常，可双击 start-labnote.bat 查看命令行日志；它会使用固定 8765 端口。
""", "utf-8")
    zip_path = os.path.join(DIST, "LabNote-Windows-x64.zip")
    if os.path.exists(zip_path):
        os.remove(zip_path)
    shutil.make_archive(zip_path[:-4], "zip", DIST, "LabNote-Windows-x64")
    print("built", zip_path)

    # 一键安装包：C# WinForms 安装器（有封面、进度、错误提示）
    installer_dir = os.path.join(ROOT, "packaging", "installer")
    cover = os.path.join(installer_dir, "cover.png")
    if not os.path.exists(cover):
        sh('%s "%s"' % (sys.executable, os.path.join(installer_dir, "make_cover.py")))
    if not os.path.exists(os.path.join(installer_dir, "labnote.ico")):
        sh('%s "%s"' % (sys.executable, os.path.join(installer_dir, "make_icon.py")))
    payload_zip = os.path.join(installer_dir, "payload.zip")
    if os.path.exists(payload_zip):
        os.remove(payload_zip)
    shutil.make_archive(payload_zip[:-4], "zip", portable)
    csc = r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    if not os.path.exists(csc):
        csc = r"C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
    final = os.path.join(DIST, "LabNote-Windows-x64-Setup.exe")
    cmd = [
        csc, "/nologo", "/codepage:65001", "/target:winexe", "/out:" + final,
        "/resource:%s,payload.zip" % payload_zip,
        "/resource:%s,cover.png" % cover,
        "/resource:%s,labnote.ico" % os.path.join(installer_dir, "labnote.ico"),
        "/r:System.Windows.Forms.dll", "/r:System.Drawing.dll",
        "/r:System.IO.Compression.FileSystem.dll", "/r:System.IO.Compression.dll",
        os.path.join(installer_dir, "Installer.cs"),
    ]
    subprocess.run(cmd, check=True)
    print("built", final)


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
演示模式：python3 app.py --demo（demo-pi / demo-stu1 / demo-stu2 / demo-stu3，密码 labnote）。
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
