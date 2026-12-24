@echo off
rem Runs finsheet from this folder in the Command Prompt.
setlocal
set "FINSHEET_COMMAND=./finsheet"
"%~dp0bin\finsheet.cmd" %*
