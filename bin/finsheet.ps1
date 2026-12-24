# Finds Python and hands over to launch.py. For PowerShell on Windows, version 5.1 or newer.
$ErrorActionPreference = 'Continue'
$python = $null
# "python" can be a stand-in that only points to the Microsoft Store, so each one has to prove itself.
$places = @(Get-Command python, python3, py -CommandType Application -All -ErrorAction SilentlyContinue | ForEach-Object { $_.Source })
if ($env:LOCALAPPDATA) {
    $places += @(Get-Item "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe", "$env:LOCALAPPDATA\Python\bin\python.exe",
        "$env:ProgramFiles\Python3*\python.exe" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
}
foreach ($place in $places) {
    & $place -c 'import sys; sys.exit(sys.version_info < (3, 9))' 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) { $python = $place; break }
}
if (-not $python) {
    [Console]::Error.WriteLine('Python 3.9 or newer is needed. Get it from https://www.python.org/downloads/ and try again.')
    exit 1
}

$list = @(foreach ($a in $args) { if ($a -is [array]) { $a -join ',' } else { "$a" } })  # F1,F4 arrives as a list
if (Test-Path Variable:PSNativeCommandArgumentPassing) {
    $PSNativeCommandArgumentPassing = 'Standard'
} else {
    # PowerShell before 7.3 drops quotes inside an argument, as in =SUMIF(A:A,"Rent",B:B), unless they are escaped.
    $list = @(foreach ($a in $list) {
        if ($a -eq '') { '""'; continue }
        $a = $a -replace '(\\*)"', '$1$1\"'
        if ($PSVersionTable.PSVersion.Major -lt 6 -and $a -match '\s') { $a = $a -replace '(\\+)$', '$1$1' }
        $a
    })
}
$before = [Console]::OutputEncoding
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false } catch { }  # not possible without a console
& $python "$PSScriptRoot/launch.py" @list
$code = $LASTEXITCODE
try { [Console]::OutputEncoding = $before } catch { }
exit $code
