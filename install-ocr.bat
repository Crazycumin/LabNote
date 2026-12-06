@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo   LabNote · 安装「扫描件 / 拍照」依赖
echo   ----------------------------------------------
echo   rapidocr + onnxruntime，约 60-100 MB，只装一次。
echo   装完重启一次 python app.py 就能传照片了。
echo.
python -m pip install -r requirements-ocr.txt
if errorlevel 1 goto mirror
goto check

:mirror
echo.
echo   直连 PyPI 没成，换清华镜像再试一次...
echo.
python -m pip install -r requirements-ocr.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 goto fail

:check
echo.
echo   检查一下能不能 import...
python -c "import rapidocr, onnxruntime; print('OCR engine OK')"
if errorlevel 1 goto fail
echo.
echo   装好了。关掉这个窗口，重启 python app.py，然后去「模板 - 上传 / 拍照」试一张。
pause
exit /b 0

:fail
echo.
echo   没装上。把上面最后几行报错发我，别自己折腾。
pause
exit /b 1
