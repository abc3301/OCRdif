@echo off
setlocal
cd /d "%~dp0"

set "CODEX_PY=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%CODEX_PY%" (
  "%CODEX_PY%" app.py
  exit /b %ERRORLEVEL%
)

py -3 app.py
if %ERRORLEVEL%==0 exit /b 0

python app.py
exit /b %ERRORLEVEL%
