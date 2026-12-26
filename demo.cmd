@echo off
setlocal
chcp 65001 >nul
pushd "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" -E -X utf8 demo.py
) else (
  python -E -X utf8 demo.py
)
set "result=%errorlevel%"
popd
pause
exit /b %result%
