param(
    [int]$TimeoutSec = 600,
    [switch]$NoSign
)
# Builds prj\OledbSqlite.vbp twice: bin\OledbSqlite-winsqlite.dll on winsqlite3.dll and bin\OledbSqlite.dll with
# SQLite linked in from cobj\*.cobj, whose directives export the sqlite3_* API as winsqlite3.dll does. VB6 /make skips the LinkBefore=replace_cobj.bat step of the
# IDE linker add-in, so for the static one a background job swaps the objects of the sqlite3win32 modules with the
# cobj ones as soon as VB writes them, before LINK runs. /make registers the DLL it builds, so the registration ends
# up on the static one in bin\OledbSqlite.dll. Both are unbound with unbind-dll.ps1 (Windows XP) and signed with bin\sign_OledbSqlite.bat unless -NoSign. Each gets
# its PDB next to it (CodeViewDebugInfo in the vbp). The winsqlite one is made from a temporary copy of the vbp with its
# own ExeName32, so its PDB gets its own name and the debug directory of the DLL points to it
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$vbp = Join-Path $PSScriptRoot 'OledbSqlite.vbp'
$winsqliteVbp = Join-Path $PSScriptRoot 'OledbSqlite-winsqlite.vbp'
$bin = Join-Path $root 'bin'
$dll = Join-Path $bin 'OledbSqlite.dll'
$winsqliteDll = Join-Path $bin 'OledbSqlite-winsqlite.dll'
$signBat = Join-Path $bin 'sign_OledbSqlite.bat'
$buildLog = Join-Path $bin 'build-dll.log'

function Remove-Dll([string]$Path) {
    if (Test-Path $Path) {
        try { Remove-Item $Path } catch { Rename-Item $Path ('{0}.{1}.old' -f [IO.Path]::GetFileNameWithoutExtension($Path), [DateTime]::Now.Ticks) }
    }
}

function Invoke-Make([string]$Vbp, [string]$OutDll) {
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    #--- a stale object (left by a failed link) is not written again by VB and gets linked in
    Remove-Item (Join-Path $bin 'sqlite3win32*.obj') -ErrorAction SilentlyContinue
    $proc = Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$Vbp`"", '/out', "`"$buildLog`"" -PassThru
    if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
        #--- a dialog (e.g. broken binary compatibility) waits for a click that never comes
        $proc.Kill()
        Write-Host "VB6 /make timed out after $TimeoutSec s"
        return $false
    }
    if (Test-Path $buildLog) {
        Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' } | Write-Host
    }
    $pdb = [IO.Path]::ChangeExtension($OutDll, '.pdb')
    if ((Test-Path $OutDll) -and -not (Test-Path $pdb)) {
        Write-Host "PDB MISSING $pdb"
        return $false
    }
    return (Test-Path $OutDll)
}

foreach ($file in $dll, $winsqliteDll) {
    Remove-Dll $file
    Remove-Dll ([IO.Path]::ChangeExtension($file, '.pdb'))
}
#--- dynamic: winsqlite3.dll
$ansi = [Text.Encoding]::GetEncoding(1251)
$text = [IO.File]::ReadAllText($vbp, $ansi) -replace '(?m)^ExeName32=[^\r\n]*', ('ExeName32="{0}"' -f (Split-Path $winsqliteDll -Leaf))
[IO.File]::WriteAllText($winsqliteVbp, $text, $ansi)
try {
    $built = Invoke-Make $winsqliteVbp $winsqliteDll
}
finally {
    Remove-Item $winsqliteVbp, ([IO.Path]::ChangeExtension($winsqliteVbp, '.vbw')) -ErrorAction SilentlyContinue
}
if (-not $built) {
    Write-Host 'BUILD FAILED (winsqlite3)'
    exit 1
}
Write-Host "built $winsqliteDll (winsqlite3)"
#--- static: SQLite of cobj\. VB writes sqlite3win32helper.obj last and LINK starts right after it, so an object that
#--- is not the cobj (VB still writing it, a copy that lost) is copied over again at once until /make ends
$job = Start-Job -ArgumentList $bin, $root -ScriptBlock {
    param($bin, $root)
    while ($true) {
        foreach ($name in 'sqlite3win32stubs', 'sqlite3win32helper') {
            $obj = Join-Path $bin "$name.obj"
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
    $built = Invoke-Make $vbp $dll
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
Write-Host "built $dll (cobj)"
& (Join-Path $PSScriptRoot 'unbind-dll.ps1') $dll $winsqliteDll
if (-not $NoSign) {
    cmd.exe /c "`"$signBat`""
    foreach ($file in $dll, $winsqliteDll) {
        $status = (Get-AuthenticodeSignature $file).Status
        if ($status -ne 'Valid') {
            Write-Host "SIGN FAILED $file ($status)"
            exit 1
        }
        Write-Host "signed $file"
    }
}
