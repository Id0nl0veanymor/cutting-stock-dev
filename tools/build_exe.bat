@echo off
chcp 936 >nul
rem ============================================================
rem PyInstaller build script (A channel T01, design doc 4.6)
rem NOTE: this file MUST stay ANSI(GBK)-encoded for cmd.exe; do not resave as UTF-8.
rem Output: dist\<exe>.exe  -> copy next to the Excel workbook
rem (vba/modConfig.bas EXE_PATH points there).
rem Acceptance: run the exe from a clean dir (no Python, no .py)
rem against a bench xlsx; @RESULT line must be parseable by the
rem VBA JsonConverter.
rem ============================================================


python -m PyInstaller --version >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 PyInstaller，请先安装：
    echo     python -m pip install pyinstaller
    exit /b 1
)

python -m PyInstaller --onefile --noconsole --clean ^
    --name 切割优化V2010二创 ^
    --hidden-import openpyxl --hidden-import et_xmlfile ^
    entry_exe.py

if errorlevel 1 (
    echo [错误] 打包失败，请检查上方日志。
    exit /b 1
)

echo [完成] 产物: dist\切割优化V2010二创.exe
echo [提示] 请将该 exe 复制到 Excel 工作簿同目录后使用。
