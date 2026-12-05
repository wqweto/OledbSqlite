param(
    [switch]$Trace,
    [switch]$NoBuild,
    [int]$TimeoutSec = 120
)
# Builds test\OledbSqliteTest.vbp with VB6 /make (calls winsqlite3.dll, no custom linker)
# and runs bin\OledbSqliteTest.exe; the results are in bin\testrun.log
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
Set-Location $root
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$exe = Join-Path $root 'bin\OledbSqliteTest.exe'
if (-not $NoBuild) {
    $buildLog = Join-Path $root 'bin\build.log'
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    if (Test-Path $exe) {
        # a killed test process can linger and lock the EXE: move it out of the way
        try { Remove-Item $exe } catch { Rename-Item $exe ("OledbSqliteTest.{0}.old" -f [DateTime]::Now.Ticks) }
    }
    Get-ChildItem (Join-Path $root 'bin') -Filter '*.old' | ForEach-Object { try { Remove-Item $_.FullName } catch { } }
    $proc = Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$root\test\OledbSqliteTest.vbp`"", '/out', "`"$buildLog`"" -Wait -PassThru
    Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' }
    if (-not (Test-Path $exe)) {
        Write-Host 'BUILD FAILED'
        exit 1
    }
}
$exeArgs = @()
if ($Trace) { $exeArgs += '/trace' }
$startArgs = @{ FilePath = $exe; PassThru = $true }
if ($exeArgs.Count -gt 0) { $startArgs.ArgumentList = $exeArgs }
$proc = Start-Process @startArgs
if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
    Get-Content (Join-Path $root 'bin\testrun.log')
    Write-Host "TEST RUN HUNG (killed after $TimeoutSec s)"
    exit 2
}
$log = Get-Content (Join-Path $root 'bin\testrun.log')
$log
$summary = $log | Select-String -Pattern '^Tests: (\d+), failed: (\d+)' | Select-Object -Last 1
if (-not $summary) {
    Write-Host 'NO TEST SUMMARY'
    exit 3
}
exit [int]$summary.Matches[0].Groups[2].Value
