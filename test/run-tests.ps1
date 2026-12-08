param(
    [switch]$Trace,
    [switch]$NoBuild,
    [switch]$PageHeap,
    [switch]$Perf,
    [switch]$ChapterScan,
    [switch]$NameScan,
    [switch]$TraceBench,
    [switch]$FtsBuild,
    [int]$MemScan = 0,
    [int]$CacheMB = 0,
    [string]$SqlDatabase = '',
    [switch]$Cobj,
    [int]$ChapterCase = 0,
    [int]$TimeoutSec = 120,
    [string]$Cdb = 'D:\TEMP\windbg\cdb.exe',
    [string]$VC98 = 'C:\Program Files (x86)\Microsoft Visual Studio\VC98'
)
# Builds test\OledbSqliteTest.vbp with VB6 /make (calls winsqlite3.dll, no custom linker)
# into test\ and runs test\OledbSqliteTest.exe under cdb: any access violation dumps registers and
# the x86 stack to test\cdb.log and fails the run. -PageHeap enables full page heap for
# the run only. The test results are in test\testrun.log
# -Cobj runs on the SQLite of the release DLL: VC98 CL.EXE links cobj\sqlite3win32helper.cobj
# into cobj\winsqlite3.dll (its stdcall sqlite3_* exports), copied next to the EXE for the run only
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
Set-Location $root
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$outDir = $PSScriptRoot
$exe = Join-Path $outDir 'OledbSqliteTest.exe'
$gflags = Join-Path (Split-Path $Cdb -Parent) 'gflags.exe'
if (-not $NoBuild) {
    $buildLog = Join-Path $outDir 'build.log'
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    if (Test-Path $exe) {
        # a killed test process can linger and lock the EXE: move it out of the way
        try { Remove-Item $exe } catch { Rename-Item $exe ("OledbSqliteTest.{0}.old" -f [DateTime]::Now.Ticks) }
    }
    Get-ChildItem $outDir -Filter '*.old' | ForEach-Object { try { Remove-Item $_.FullName } catch { } }
    $proc = Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$root\test\OledbSqliteTest.vbp`"", '/out', "`"$buildLog`"" -Wait -PassThru
    Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' }
    if (-not (Test-Path $exe)) {
        Write-Host 'BUILD FAILED'
        exit 1
    }
}
# first g skips the initial breakpoint, second the WOW64 one; on AV dump the x86 context and quit
$script = Join-Path $outDir 'cdb.script'
$cdbLog = Join-Path $outDir 'cdb.log'
@'
sxe -c ".echo TEST-AV;r;kb 60;ub @eip L20;q" av
sxe -c ".echo TEST-SOV;kb 60;q" sov
g
g
q
'@ | Set-Content -Path $script -Encoding Ascii
if (Test-Path $cdbLog) { Remove-Item $cdbLog }
$testLog = Join-Path $outDir 'testrun.log'
if (Test-Path $testLog) { Remove-Item $testLog }
$cdbArgs = "-y `"$outDir;srv*`" -logo `"$cdbLog`" -cf `"$script`" `"$exe`""
if ($Trace) { $cdbArgs += ' /trace' }
if ($Perf) { $cdbArgs += ' /perf' }
# perf runs use the normal heap: a debugger-started process gets the slow debug heap without -hd
if ($Perf -or $ChapterScan -or $NameScan -or $TraceBench -or $FtsBuild -or $MemScan) { $cdbArgs = '-hd ' + $cdbArgs }
if ($ChapterScan) { $cdbArgs += ' /chapscan' + $(if ($ChapterCase) { ":$ChapterCase" } else { '' }) }
if ($NameScan) { $cdbArgs += ' /namescan' }
if ($TraceBench) { $cdbArgs += ' /tracebench' }
if ($FtsBuild) { $cdbArgs += ' /ftsbuild' }
if ($MemScan) { $cdbArgs += " /memscan:$MemScan" }
if ($CacheMB) { $cdbArgs += " /cachemb:$CacheMB" }
if ($SqlDatabase) { $cdbArgs += " /sqldb:$SqlDatabase" }
if ($PageHeap) { & $gflags /p /enable OledbSqliteTest.exe /full | Out-Null }
$cobjDir = Join-Path $root 'cobj'
$cobjDll = Join-Path $cobjDir 'winsqlite3.dll'
$localDll = Join-Path $outDir 'winsqlite3.dll'
if ($Cobj) {
    $helper = Join-Path $cobjDir 'sqlite3win32helper.cobj'
    if (-not (Test-Path $cobjDll) -or (Get-Item $cobjDll).LastWriteTime -lt (Get-Item $helper).LastWriteTime) {
        $work = Join-Path $env:TEMP ('osq_cobj_' + [Guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory $work | Out-Null
        $oldPath = $env:PATH
        $env:PATH = "$VC98\Bin;$(Split-Path $VC98 -Parent)\Common\MSDev98\Bin;$env:PATH"
        $env:LIB = "$VC98\Lib"
        Push-Location $work
        try {
            Copy-Item $helper 'sqlite3win32helper.obj'
            # exports every stdcall sqlite3_* the object defines under its undecorated name, as winsqlite3.dll does
            $syms = & "$VC98\Bin\DUMPBIN.EXE" /symbols sqlite3win32helper.obj | Select-String -Pattern 'SECT\w+.*External\s+\|\s+(_sqlite3_\w+@\d+)' |
                ForEach-Object { $_.Matches[0].Groups[1].Value } | Sort-Object -Unique
            @('LIBRARY winsqlite3', 'EXPORTS') + ($syms | ForEach-Object { '    ' + $_.Substring(1, $_.LastIndexOf('@') - 1) + '=' + $_ }) |
                Set-Content -Path 'winsqlite3.def' -Encoding Ascii
            & "$VC98\Bin\CL.EXE" /nologo /MD /LD sqlite3win32helper.obj /Fewinsqlite3.dll /link /DEF:winsqlite3.def kernel32.lib user32.lib | Out-Null
            if (-not (Test-Path 'winsqlite3.dll')) {
                Write-Host 'COBJ LINK FAILED'
                exit 1
            }
            Copy-Item 'winsqlite3.dll' $cobjDll -Force
        }
        finally {
            Pop-Location
            $env:PATH = $oldPath
            Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    Copy-Item $cobjDll $localDll -Force
}
try {
    $proc = Start-Process -FilePath $Cdb -ArgumentList $cdbArgs -PassThru -WindowStyle Hidden
    $hung = -not $proc.WaitForExit($TimeoutSec * 1000)
    if ($hung) {
        Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
        Get-Process OledbSqliteTest -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}
finally {
    if ($PageHeap) { & $gflags /p /disable OledbSqliteTest.exe | Out-Null }
    if ($Cobj) { Remove-Item $localDll -Force -ErrorAction SilentlyContinue }
}
if (Test-Path $testLog) { Get-Content $testLog }
if ($hung) {
    Write-Host "TEST RUN HUNG (killed after $TimeoutSec s)"
    exit 2
}
$crash = Select-String -Path $cdbLog -Pattern '^TEST-(AV|SOV)' -ErrorAction SilentlyContinue
if ($crash) {
    $lines = Get-Content $cdbLog
    $start = [array]::IndexOf($lines, $crash[0].Line)
    Write-Host 'TEST RUN CRASHED, see test\cdb.log'
    $lines | Select-Object -Skip $start -First 40
    exit 4
}
$summary = Get-Content $testLog -ErrorAction SilentlyContinue | Select-String -Pattern '^Tests: (\d+), failed: (\d+)' | Select-Object -Last 1
if (-not $summary) {
    Write-Host 'NO TEST SUMMARY'
    exit 3
}
exit [int]$summary.Matches[0].Groups[2].Value
