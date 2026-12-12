param(
    [switch]$NoBuild,
    [switch]$Interactive,
    [switch]$ServerOnly,
    [switch]$Db2,
    [switch]$InvDocs,
    [switch]$Trace,
    [string]$Db3,
    [int]$TimeoutSec = 300,
    [string]$Cdb = 'D:\TEMP\windbg\cdb.exe',
    [string]$Rc = 'C:\Program Files (x86)\Microsoft SDKs\Windows\v7.1A\Bin\RC.Exe'
)
# Builds test\grid\OledbSqliteGrid.vbp (manifest embedded from OledbSqliteGrid.res) and runs
# test\grid\OledbSqliteGrid.exe /auto under cdb: loads test\test_db1.db contragents in GridEX with
# client and server cursors, runs quick filters and writes the timings to test\grid\gridtest.log.
# Breaks only on second chance AVs: VB6 raises error 91 (method call on Nothing) as a first-chance AV,
# GridEX20 hits hundreds of those under On Error Resume Next.
# -Interactive starts the form without /auto and without cdb, -ServerOnly skips the client cursor pass,
# -Db2 loads test\test_db2.db instead of test\test_db1.db, -InvDocs the sales documents (frmInvDocs, table documents)
# instead of the contragents, -Trace writes the provider trace to test\grid\gridtrace.log, -Db3 <file> adds <file>
# as DB3 to the databases combo and loads it (e.g. -Db3 \\server\share\test_db1.db).
$ErrorActionPreference = 'Stop'
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Set-Location $root
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$outDir = $PSScriptRoot
$exe = Join-Path $outDir 'OledbSqliteGrid.exe'
if (-not $NoBuild) {
    Push-Location $PSScriptRoot
    try { & $Rc OledbSqliteGrid.rc | Out-Null } finally { Pop-Location }
    if ($LASTEXITCODE -ne 0) {
        Write-Host 'RC FAILED'
        exit 1
    }
    $buildLog = Join-Path $outDir 'build-grid.log'
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    if (Test-Path $exe) {
        try { Remove-Item $exe } catch { Rename-Item $exe ("OledbSqliteGrid.{0}.old" -f [DateTime]::Now.Ticks) }
    }
    Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$PSScriptRoot\OledbSqliteGrid.vbp`"", '/out', "`"$buildLog`"" -Wait | Out-Null
    Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' }
    if (-not (Test-Path $exe)) {
        Write-Host 'BUILD FAILED'
        exit 1
    }
}
$db3Arg = if ($Db3) { ' "/db3:' + $Db3 + '"' } else { '' }
if ($Interactive) {
    $exeArgs = @()
    if ($Db2) { $exeArgs += '/db2' }
    if ($InvDocs) { $exeArgs += '/invdocs' }
    if ($Db3) { $exeArgs += $db3Arg }
    if ($exeArgs) { Start-Process -FilePath $exe -ArgumentList $exeArgs } else { Start-Process -FilePath $exe }
    exit 0
}
$script = Join-Path $outDir 'cdb-grid.script'
$cdbLog = Join-Path $outDir 'cdb-grid.log'
@'
sxd -c ".echo FIRST-AV;kb 8;gn" -c2 ".echo TEST-AV;r;kb 60;ub @eip L20;q" av
sxe -c ".echo TEST-SOV;kb 60;q" sov
g
g
q
'@ | Set-Content -Path $script -Encoding Ascii
if (Test-Path $cdbLog) { Remove-Item $cdbLog }
$gridLog = Join-Path $outDir 'gridtest.log'
if (Test-Path $gridLog) { Remove-Item $gridLog }
$traceLog = Join-Path $outDir 'gridtrace.log'
if (Test-Path $traceLog) { Remove-Item $traceLog }
# a process started under a debugger gets the slow debug heap otherwise
$env:_NO_DEBUG_HEAP = '1'
$proc = Start-Process -FilePath $Cdb -ArgumentList "-y `"$outDir;srv*`" -logo `"$cdbLog`" -cf `"$script`" `"$exe`" /auto$(if ($ServerOnly) { ' /server' })$(if ($Db2) { ' /db2' })$(if ($InvDocs) { ' /invdocs' })$(if ($Trace) { ' /trace' })$db3Arg" -PassThru -WindowStyle Hidden
$hung = -not $proc.WaitForExit($TimeoutSec * 1000)
if ($hung) {
    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
    Get-Process OledbSqliteGrid -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
if (Test-Path $gridLog) { Get-Content $gridLog -Encoding ([Text.Encoding]::GetEncoding(1251)) }
if ($hung) {
    Write-Host "GRID TEST HUNG (killed after $TimeoutSec s)"
    exit 2
}
$crash = Select-String -Path $cdbLog -Pattern '^TEST-(AV|SOV)' -ErrorAction SilentlyContinue
if ($crash) {
    $lines = Get-Content $cdbLog
    $start = [array]::IndexOf($lines, $crash[0].Line)
    Write-Host 'GRID TEST CRASHED, see test\grid\cdb-grid.log'
    $lines | Select-Object -Skip $start -First 40
    exit 4
}
if (-not (Select-String -Path $gridLog -Pattern '^done$' -Quiet -ErrorAction SilentlyContinue)) {
    Write-Host 'GRID TEST DID NOT FINISH'
    exit 3
}
if (Select-String -Path $gridLog -Pattern '^Error' -Quiet) {
    exit 5
}
exit 0
