@echo off
rem ============================================================================
rem  Cable model converter - launcher
rem  Finds a Python 3 (3.9+) with openpyxl, then starts the GUI.
rem  If nothing is found, a portable Python can be placed in .\runtime\python.exe
rem ============================================================================
setlocal EnableDelayedExpansion
cd /d "%~dp0"

rem --- locate the GUI script (avoids non-ASCII text in this file) -------------
set "APP="
for %%F in ("%~dp0*.pyw") do set "APP=%%~fF"
if not defined APP (
  echo [ERROR] GUI script .pyw not found in this folder.
  pause
  exit /b 1
)

rem --- candidate interpreters ------------------------------------------------
set "PY="
call :probe "%~dp0runtime\python.exe"
call :probe "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
call :probe "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
call :probe "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
call :probe "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
call :probe "%LOCALAPPDATA%\Programs\Python\Python39\python.exe"
call :probe "C:\Python313\python.exe"
call :probe "C:\Python312\python.exe"
call :probe "C:\Python311\python.exe"
call :probe "C:\Python310\python.exe"
call :probe "C:\Python39\python.exe"
call :probe "C:\ProgramData\miniconda3\python.exe"
call :probe "C:\ProgramData\anaconda3\python.exe"
call :probe "%USERPROFILE%\anaconda3\python.exe"
call :probe "%USERPROFILE%\miniconda3\python.exe"
call :probe "C:\Users\Administrator\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
for %%C in (python python3 py) do (
  if not defined PY call :probe_path %%C
)

if not defined PY (
  echo.
  echo [ERROR] Python 3.9+ with openpyxl was not found on this computer.
  echo.
  echo   Option 1: install Python 3.9+ from https://www.python.org/downloads/
  echo             then run:  pip install openpyxl
  echo   Option 2: put a portable Python in this folder as  runtime\python.exe
  echo             openpyxl must be installed in it as well
  echo.
  pause
  exit /b 1
)

rem --- prefer pythonw.exe so no console window stays open --------------------
set "PYW="
for %%D in ("%PY%") do set "BINDIR=%%~dpD"
if exist "%BINDIR%pythonw.exe" set "PYW=%BINDIR%pythonw.exe"
if defined PYW (
  start "" "%PYW%" "%APP%" %* >nul 2>&1
) else (
  start "" "%PY%" "%APP%" %* >nul 2>&1
)
exit /b 0

rem ---------------------------------------------------------------------------
:probe
if defined PY goto :eof
if not exist "%~1" goto :eof
"%~1" -c "import openpyxl,sys; sys.exit(0 if sys.version_info>=(3,9) else 1)" >nul 2>&1
if errorlevel 1 goto :eof
set "PY=%~1"
goto :eof

:probe_path
if defined PY goto :eof
where %~1 >nul 2>&1
if errorlevel 1 goto :eof
for /f "delims=" %%P in ('where %~1 2^>nul') do (
  if not defined PY (
    call :probe "%%P"
  )
)
goto :eof
