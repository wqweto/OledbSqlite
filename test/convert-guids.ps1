param(
    [Parameter(Mandatory = $true)][string]$Database,
    [string]$Sqlite = 'C:\msys64\ucrt64\bin\sqlite3.exe'
)
# Rewrites the {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} text of all UNIQUEIDENTIFIER/GUID columns of
# a database as 16-byte blobs in SQL Server's binary(16) order (Data1, Data2, Data3 little-endian),
# which the provider reads as adGUID and osq_guid() produces, then VACUUMs the file.
# Other values (NULLs, blobs, text that is no GUID) stay as they are. Needs sqlite3.exe 3.41+ (unhex)
$ErrorActionPreference = 'Stop'
$Database = (Resolve-Path $Database).Path
$sizeBefore = (Get-Item $Database).Length
$list = & $Sqlite -bail -separator ([char]1) $Database "SELECT m.name, p.name FROM sqlite_master m, pragma_table_info(m.name) p WHERE m.type = 'table' AND m.name NOT LIKE 'sqlite%' AND (upper(p.type) GLOB '*UNIQUEIDENTIFIER*' OR upper(p.type) GLOB '*GUID*') ORDER BY m.name, p.cid"
if ($LASTEXITCODE -ne 0) { throw "sqlite3 failed with exit code $LASTEXITCODE" }
$tables = [ordered]@{}
foreach ($line in $list) {
    $table, $col = $line -split [char]1
    if (-not $tables.Contains($table)) { $tables[$table] = @() }
    $tables[$table] += $col
}
$sql = @('PRAGMA synchronous = OFF;', 'BEGIN;')
foreach ($table in $tables.Keys) {
    $sets = foreach ($col in $tables[$table]) {
        $c = '"' + $col.Replace('"', '""') + '"'
        $hex = (@(8, 6, 4, 2, 13, 11, 18, 16) | ForEach-Object { "substr($c, $_, 2)" }) -join ' || '
        "$c = CASE WHEN typeof($c) = 'text' AND length($c) = 38 AND $c GLOB '{*-*-*-*-*}' THEN coalesce(unhex($hex || substr($c, 21, 4) || substr($c, 26, 12)), $c) ELSE $c END"
    }
    $sql += "UPDATE `"$($table.Replace('"', '""'))`" SET " + ($sets -join ', ') + ';'
    Write-Host "$table`: $($tables[$table].Count) GUID columns"
}
$sql += @('COMMIT;', 'VACUUM;')
$sql -join "`n" | & $Sqlite -bail $Database
if ($LASTEXITCODE -ne 0) { throw "sqlite3 failed with exit code $LASTEXITCODE" }
Write-Host ("{0}: {1:0.0} MB -> {2:0.0} MB" -f $Database, ($sizeBefore / 1MB), ((Get-Item $Database).Length / 1MB))
