@echo off
setlocal
cd /d "%~dp0"

set "CODEX_PY=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%CODEX_PY%" (
  "%CODEX_PY%" -m pip install -r requirements.txt
  exit /b %ERRORLEVEL%
)

py -3 -m pip install -r requirements.txt
if %ERRORLEVEL%==0 exit /b 0

python -m pip install -r requirements.txt
exit /b %ERRORLEVEL%
