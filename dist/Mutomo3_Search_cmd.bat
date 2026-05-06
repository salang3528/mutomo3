@echo off
REM EXE 없이 Python으로 검색 (문제 있을 때 임시로 사용)
cd /d "%~dp0.."
set "PYTHONPATH=%~dp0src"
echo PYTHONPATH=%PYTHONPATH%
echo master: %CD%\output\master.xlsx
python -m mutomo3.cli
echo.
pause
