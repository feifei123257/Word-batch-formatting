@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 goto no_python

python -c "import docx" >nul 2>nul
if errorlevel 1 (
    echo 正在安装 python-docx……
    python -m pip install -r requirements.txt
    if errorlevel 1 goto no_docx
)

where pythonw >nul 2>nul
if errorlevel 1 (
    python word_layout_assistant.py
) else (
    start "" pythonw word_layout_assistant.py
)
exit /b 0

:no_python
echo 未找到 Python。请先安装 Python 3.10 或更高版本，并勾选 Add Python to PATH。
pause
exit /b 1

:no_docx
echo 依赖安装失败，请手动运行：python -m pip install python-docx
pause
exit /b 1