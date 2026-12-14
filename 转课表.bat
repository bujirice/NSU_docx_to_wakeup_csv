@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
set "PYTHONIOENCODING=utf-8"
set "PY=C:\Users\admin\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if not exist "%PY%" set "PY=python"

set "SRC=%~1"
if "%SRC%"=="" (
  for %%F in ("%~dp0*.docx") do (
    if not defined SRC set "SRC=%%~fF"
  )
)

if "%SRC%"=="" (
  echo.
  echo   Drag a Word timetable ^(.docx^) onto this file.
  echo   Or drop it next to this bat and double-click.
  echo.
  pause
  exit /b 1
)

echo.
echo   Source : %SRC%
echo   Output : same folder, .csv next to the .docx
echo.
"%PY%" "%~dp0docx2wakeup.py" "%SRC%" --csv-only
echo.
pause
