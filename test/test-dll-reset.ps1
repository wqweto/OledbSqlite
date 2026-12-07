param(
    [string]$Dir = (Join-Path (Split-Path $PSScriptRoot -Parent) 'bin'),
    [switch]$Query,
    [switch]$KeepProvider
)
# Failing test: OledbSqlite.dll gets reset by the VB runtime under a live ADO connection
# once the client releases its last Provider object. Must run in 32-bit PowerShell:
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -File test-dll-reset.ps1
# Exit 0 = PASS, 1 = FAIL (data source terminated while the connection is open, or the DLL still loaded once
# everything is released), 2 = setup error
# -KeepProvider holds the Provider for the whole run (the client-side workaround, passes)
# -Query also runs a statement on the connection afterwards (crashes the process when FAIL)
$ErrorActionPreference = 'Stop'
if ([IntPtr]::Size -ne 4) {
    Write-Host 'run in 32-bit PowerShell (SysWOW64)'
    exit 2
}
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Namespace Osq -Name Native -MemberDefinition @'
[DllImport("ole32.dll")] public static extern void CoFreeUnusedLibrariesEx(uint dwUnloadDelay, uint dwReserved);
'@
$db = Join-Path $Dir 'dllreset.db'
$trace = Join-Path $Dir 'dllreset-trace.log'
Remove-Item $db, $trace -ErrorAction SilentlyContinue
$provider = New-Object -ComObject OledbSqlite.Provider
$provider.StartTrace($trace)
$cn = $provider.SqliteOpenConnection("Data Source=""$db"";Mode=ReadWriteCreate")
$cn.Execute('CREATE TABLE t (id INTEGER PRIMARY KEY, name TEXT)', [ref]$null, 1 + 128) | Out-Null
# --- the client keeps only the ADO connection, as ADO clients do
if (-not $KeepProvider) {
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($provider)
    $provider = $null
}
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
# --- what any message loop of a host does: COM asks DllCanUnloadNow, VB posts its reset
for ($idx = 0; $idx -lt 20; $idx++) {
    [Osq.Native]::CoFreeUnusedLibrariesEx(0, 0)
    [System.Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 50
}
$failed = (Select-String -Path $trace -Pattern 'CoRevokeClassObject' -SimpleMatch -Quiet)
if ($failed) {
    Write-Host 'FAIL: data source terminated (CoRevokeClassObject) while the ADO connection is still open'
} else {
    Write-Host 'PASS: data source alive while the ADO connection is open'
}
if ($Query) {
    $rs = $cn.Execute('SELECT COUNT(*) FROM t')
    Write-Host ('query ok: ' + $rs.Fields.Item(0).Value)
    $rs.Close()
}
$cn.Close()
# --- with every object released the keep-alive goes too, so the DLL can unload
[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($cn)
$cn = $null
if ($provider) {
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($provider)
    $provider = $null
}
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
for ($idx = 0; $idx -lt 20; $idx++) {
    [Osq.Native]::CoFreeUnusedLibrariesEx(0, 0)
    [System.Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 50
}
if ((Get-Process -Id $PID).Modules | Where-Object { $_.ModuleName -eq 'OledbSqlite.dll' }) {
    Write-Host 'FAIL: OledbSqlite.dll still loaded after every object was released'
    $failed = $true
} else {
    Write-Host 'PASS: OledbSqlite.dll unloaded after every object was released'
}
if ($failed) { exit 1 }
exit 0
