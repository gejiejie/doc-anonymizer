@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PYW=%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
if exist "%PYW%" (
    start "" "%PYW%" "文档脱敏助手.py"
    goto :eof
)

where pyw >nul 2>nul && (
    start "" pyw "文档脱敏助手.py"
    goto :eof
)

where pythonw >nul 2>nul && (
    start "" pythonw "文档脱敏助手.py"
    goto :eof
)

echo 没找到可用的 Python，请把本文件夹里的 文档脱敏助手.exe 双击运行，
echo 或先安装 Python 3（安装时勾选 tcl/tk 和 pip）。
pause