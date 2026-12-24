@echo off
rem Finds Python and hands over to launch.py. For the Command Prompt. PowerShell uses finsheet.ps1, which keeps quotes in formulas.
setlocal DisableDelayedExpansion
rem Do not run programs from the current folder: it holds someone's files.
set "NoDefaultCurrentDirectoryInExePath=1"
set "PY="
for %%N in (python.exe python3.exe py.exe) do for /f "delims=" %%P in ('%SystemRoot%\System32\where.exe $PATH:%%N 2^>nul') do if not defined PY call :try "%%P"
for /d %%D in ("%LocalAppData%\Programs\Python\Python3*" "%LocalAppData%\Python\bin" "%ProgramFiles%\Python3*") do if not defined PY call :try "%%~D\python.exe"
if not defined PY (
  echo Python 3.9 or newer is needed. Get it from https://www.python.org/downloads/ and try again. 1>&2
  exit /b 1
)
"%PY%" "%~dp0launch.py" %*
exit /b %ERRORLEVEL%

:try
rem "python" can be a stand-in that only points to the Microsoft Store, so each one has to prove itself.
"%~1" -c "import sys; sys.exit(sys.version_info < (3, 9))" >nul 2>nul && set "PY=%~1"
exit /b 0
