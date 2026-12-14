@echo off
rem Start the Parts Management mock MTSC / eMARS server.
rem Usage:  start-server.cmd [<PartsMgmt folder>] [port]
rem Default data folder: ..\..\..\PartsMgmt relative to this script, port 8765.
setlocal
set ROOT=%~1
if "%ROOT%"=="" set ROOT=%~dp0..\..\..\PartsMgmt
set PORT=%~2
if "%PORT%"=="" set PORT=8765
where python >nul 2>nul
if errorlevel 1 (
  echo Python 3 was not found on PATH. Install Python or run server.py with any Python 3.
  pause
  exit /b 1
)
python "%~dp0server.py" --root "%ROOT%" --port %PORT%
pause