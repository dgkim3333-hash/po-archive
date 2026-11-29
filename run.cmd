@echo off
setlocal
set "HERE=%~dp0"
set "PY=%HERE%.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=C:\dev\po-workroom\.venv\Scripts\python.exe"
if exist "%PY%" goto run
where uv >nul 2>nul
if errorlevel 1 goto nopython
pushd "%HERE%"
uv run --no-dev python -m archive %*
set "CODE=%errorlevel%"
popd
exit /b %CODE%
:run
pushd "%HERE%"
set "PYTHONUTF8=1"
"%PY%" -m archive %*
set "CODE=%errorlevel%"
popd
exit /b %CODE%
:nopython
echo STOP: python not found. Tell the owner. ^(checked: this folder .venv, C:\dev\po-workroom\.venv, uv^)
exit /b 1
