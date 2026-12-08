param(
    [string]$Rc = 'C:\Program Files (x86)\Microsoft SDKs\Windows\v7.1A\Bin\RC.Exe'
)
# Builds test\grid\OledbSqliteGrid.vbp twice: test\grid\OledbSqliteGrid-static.exe with SQLite linked in from cobj\*.cobj and
# test\grid\OledbSqliteGrid.exe on winsqlite3.dll. VB6 /make skips the LinkBefore=replace_cobj.bat step of the IDE linker
# add-in, so for the static one a background job swaps the objects of the sqlite3win32 modules with the cobj ones as
# soon as VB writes them, before LINK runs.
$ErrorActionPreference = 'Stop'
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$vbp = Join-Path $PSScriptRoot 'OledbSqliteGrid.vbp'
$outDir = $PSScriptRoot
$exe = Join-Path $outDir 'OledbSqliteGrid.exe'
$staticExe = Join-Path $outDir 'OledbSqliteGrid-static.exe'
$buildLog = Join-Path $outDir 'build-grid.log'

function Remove-Exe([string]$Path) {
    if (Test-Path $Path) {
        try { Remove-Item $Path } catch { Rename-Item $Path ('{0}.{1}.old' -f [IO.Path]::GetFileNameWithoutExtension($Path), [DateTime]::Now.Ticks) }
    }
}

function Invoke-Make {
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    #--- a stale object (left by a failed link) is not written again by VB and gets linked in
    Remove-Item (Join-Path $outDir 'sqlite3win32*.obj') -ErrorAction SilentlyContinue
    Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$vbp`"", '/out', "`"$buildLog`"" -Wait | Out-Null
    Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' } | Write-Host
    return (Test-Path $exe)
}

Push-Location $PSScriptRoot
try { & $Rc OledbSqliteGrid.rc | Out-Null } finally { Pop-Location }
if ($LASTEXITCODE -ne 0) {
    Write-Host 'RC FAILED'
    exit 1
}
Remove-Exe $exe
Remove-Exe $staticExe
#--- static: SQLite of cobj\. VB writes sqlite3win32helper.obj last and LINK starts right after it, so an object that
#--- is not the cobj (VB still writing it, a copy that lost) is copied over again at once until /make ends
$job = Start-Job -ArgumentList $outDir, $root -ScriptBlock {
    param($outDir, $root)
    while ($true) {
        foreach ($name in 'sqlite3win32stubs', 'sqlite3win32helper') {
            $obj = Join-Path $outDir "$name.obj"
            $cobj = Join-Path $root "cobj\$name.cobj"
            try {
                if ((Test-Path $obj) -and (Get-Item $obj -ErrorAction Stop).Length -ne (Get-Item $cobj).Length) {
                    Copy-Item $cobj $obj -Force -ErrorAction Stop
                    $name
                }
            } catch { }
        }
    }
}
try {
    #--- the job starts slowly, VB must not write the objects before it watches
    Start-Sleep -Seconds 2
    $built = Invoke-Make
}
finally {
    Stop-Job $job
    $swapped = @(Receive-Job $job | Sort-Object -Unique)
    Remove-Job $job
}
if (-not $built) {
    Write-Host 'BUILD FAILED (static)'
    exit 1
}
if ($swapped.Count -ne 2) {
    Write-Host "COBJ SWAP FAILED ($($swapped -join ', '))"
    exit 1
}
Move-Item $exe $staticExe
Write-Host "built $staticExe (cobj)"
#--- dynamic: winsqlite3.dll
if (-not (Invoke-Make)) {
    Write-Host 'BUILD FAILED'
    exit 1
}
Write-Host "built $exe (winsqlite3)"