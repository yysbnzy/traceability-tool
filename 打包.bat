@echo off
chcp 65001 >nul
cd /d %~dp0
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --name TraceabilityTool --add-data "templates;templates" traceability_v3_1.py
if errorlevel 1 (
    echo 打包失败，请检查上方日志。
    pause
    exit /b 1
)
echo 打包完成：dist\TraceabilityTool.exe
pause
