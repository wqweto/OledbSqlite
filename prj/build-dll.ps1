param(
    [int]$TimeoutSec = 600,
    [switch]$NoSign
)
# Builds prj\OledbSqlite.vbp twice: bin\OledbSqlite-winsqlite.dll on winsqlite3.dll and bin\OledbSqlite.dll with
# SQLite linked in from cobj\*.cobj, compressed with UPX. VB6 /make skips the LinkBefore=replace_cobj.bat step of the
# IDE linker add-in, so for the static one a background job swaps the objects of the sqlite3win32 modules with the
# cobj ones as soon as VB writes them, before LINK runs. /make registers the DLL it builds, so the registration ends
# up on the static one in bin\OledbSqlite.dll. Both are signed with bin\sign_OledbSqlite.bat unless -NoSign
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$vb6 = 'C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE'
$upx = 'D:\Utils\upx.exe'
$vbp = Join-Path $PSScriptRoot 'OledbSqlite.vbp'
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

function Invoke-Make {
    if (Test-Path $buildLog) { Remove-Item $buildLog }
    #--- a stale object (left by a failed link) is not written again by VB and gets linked in
    Remove-Item (Join-Path $bin 'sqlite3win32*.obj') -ErrorAction SilentlyContinue
    $proc = Start-Process -FilePath $vb6 -ArgumentList '/make', "`"$vbp`"", '/out', "`"$buildLog`"" -PassThru
    if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
        #--- a dialog (e.g. broken binary compatibility) waits for a click that never comes
        $proc.Kill()
        Write-Host "VB6 /make timed out after $TimeoutSec s"
        return $false
    }
    if (Test-Path $buildLog) {
        Get-Content $buildLog | Where-Object { $_ -and $_ -notmatch 'can not be public' -and $_ -notmatch 'has been changed to private' } | Write-Host
    }
    return (Test-Path $dll)
}

Remove-Dll $dll
Remove-Dll $winsqliteDll
#--- dynamic: winsqlite3.dll
if (-not (Invoke-Make)) {
    Write-Host 'BUILD FAILED (winsqlite3)'
    exit 1
}
Move-Item $dll $winsqliteDll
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
& $upx -9 -q $dll | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host "UPX FAILED ($LASTEXITCODE)"
    exit 1
}
Write-Host "built $dll (cobj, UPX)"
if (-not $NoSign) {
    #--- signed after UPX, which would break the signature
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
