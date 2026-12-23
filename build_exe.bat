@echo off
REM Keep this file ASCII-only: cmd.exe can misread batch files with UTF-8 Chinese text.
REM All messages and build steps are in build_exe.py.
cd /d "%~dp0"
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py"
if not defined PY goto nopython
if not exist "build_exe.py" goto noscript
%PY% build_exe.py
goto end
:nopython
echo [ERROR] Python not found. Install Python 3.10+ and tick "Add Python to PATH".
goto end
:noscript
echo [ERROR] build_exe.py not found. Put it in the same folder as this file.
:end
echo.
pause
