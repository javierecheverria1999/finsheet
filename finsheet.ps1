# Runs finsheet from this folder in PowerShell. If Windows says scripts are disabled, use .\finsheet.cmd instead.
$before = $env:FINSHEET_COMMAND
try { $env:FINSHEET_COMMAND = './finsheet'; & "$PSScriptRoot/bin/finsheet.ps1" @args } finally { $env:FINSHEET_COMMAND = $before }
exit $LASTEXITCODE
