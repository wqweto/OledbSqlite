param(
    [string]$Server = 'UCSDB',
    [string]$Database = 'Dreem20_Meik_2026_11_28',
    [datetime]$ToDate = '2026-11-28',
    [string]$Sqlite = 'C:\msys64\ucrt64\bin\sqlite3.exe',
    [int]$TimeoutSec = 900
)
# Copies the results of usp_nom_Get_Contragents (all 27 parameters NULL) and
# usp_inv_Get_Documents (the 3 months up to -ToDate) from SQL Server into
# bin\test_meik.db as tables contragents and documents (one table per result set).
# The database holds customer data: *.db stays out of git.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
Set-Location $root
$outFile = Join-Path $root 'bin\test_meik.db'
$inv = [Globalization.CultureInfo]::InvariantCulture

function Get-SqliteType($row) {
    $name = $row.DataTypeName.ToLower()
    $size = [int]$row.ColumnSize
    switch -regex ($name) {
        '^(int)$' { return 'INT' }
        '^bigint$' { return 'BIGINT' }
        '^smallint$' { return 'SMALLINT' }
        '^tinyint$' { return 'TINYINT' }
        '^bit$' { return 'BIT' }
        '^(decimal|numeric)$' { return "DECIMAL($($row.NumericPrecision),$($row.NumericScale))" }
        '^(money|smallmoney)$' { return 'MONEY' }
        '^float$' { return 'FLOAT' }
        '^real$' { return 'REAL' }
        '^(datetime|datetime2|smalldatetime|datetimeoffset)$' { return 'DATETIME' }
        '^date$' { return 'DATE' }
        '^time$' { return 'TIME' }
        '^n?(var)?char$' { if ($size -gt 0 -and $size -lt 8000) { return "NVARCHAR($size)" } else { return 'TEXT' } }
        '^uniqueidentifier$' { return 'UNIQUEIDENTIFIER' }
        '^(binary|varbinary)$' { if ($size -gt 0 -and $size -lt 8000) { return "VARBINARY($size)" } else { return 'BLOB' } }
        '^(image|timestamp|rowversion)$' { return 'BLOB' }
        default { return 'TEXT' }
    }
}

function Format-SqliteValue($value) {
    if ($value -is [DBNull] -or $null -eq $value) { return 'NULL' }
    switch ($value.GetType().Name) {
        'String' { return "'" + $value.Replace("'", "''") + "'" }
        'Boolean' { if ($value) { return '1' } else { return '0' } }
        'DateTime' { return "'" + $value.ToString('yyyy-MM-dd HH:mm:ss.fff', $inv) + "'" }
        'DateTimeOffset' { return "'" + $value.DateTime.ToString('yyyy-MM-dd HH:mm:ss.fff', $inv) + "'" }
        'TimeSpan' { return "'" + $value.ToString('hh\:mm\:ss', $inv) + "'" }
        'Guid' { return "X'" + [BitConverter]::ToString($value.ToByteArray()).Replace('-', '') + "'" }
        'Byte[]' { return "X'" + [BitConverter]::ToString($value).Replace('-', '') + "'" }
        'Double' { return $value.ToString('R', $inv) }
        'Single' { return $value.ToString('R', $inv) }
        default { return [Convert]::ToString($value, $inv) }
    }
}

function Get-ExecText($conn, $proc, $values) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = "SELECT name FROM sys.parameters WHERE object_id = OBJECT_ID('$proc') ORDER BY parameter_id"
    $reader = $cmd.ExecuteReader()
    $params = @()
    while ($reader.Read()) {
        $name = $reader.GetString(0)
        $params += if ($values.ContainsKey($name)) { "$name = $($values[$name])" } else { "$name = NULL" }
    }
    $reader.Close()
    return "EXEC $proc " + ($params -join ', ')
}

function Export-Results($conn, $sql, $table, $writer) {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = $sql
    $cmd.CommandTimeout = $TimeoutSec
    $reader = $cmd.ExecuteReader()
    $set = 0
    do {
        if ($reader.FieldCount -eq 0) { continue }
        $set++
        $name = if ($set -eq 1) { $table } else { "${table}_$set" }
        $schema = $reader.GetSchemaTable()
        $seen = @{}
        $cols = @()
        foreach ($row in $schema.Rows) {
            $col = [string]$row.ColumnName
            if (-not $col) { $col = "Column$($cols.Count + 1)" }
            $base = $col
            $n = 1
            while ($seen.ContainsKey($col.ToLower())) { $n++; $col = "${base}_$n" }
            $seen[$col.ToLower()] = $true
            $cols += '"' + $col.Replace('"', '""') + '" ' + (Get-SqliteType $row)
        }
        $writer.WriteLine("DROP TABLE IF EXISTS `"$name`";")
        $writer.WriteLine("CREATE TABLE `"$name`" (" + ($cols -join ', ') + ");")
        $values = New-Object object[] $reader.FieldCount
        $count = 0
        while ($reader.Read()) {
            [void]$reader.GetValues($values)
            $writer.WriteLine("INSERT INTO `"$name`" VALUES (" + (($values | ForEach-Object { Format-SqliteValue $_ }) -join ',') + ");")
            $count++
        }
        Write-Host "$name`: $($reader.FieldCount) columns, $count rows"
    } while ($reader.NextResult())
    $reader.Close()
}

$conn = New-Object System.Data.SqlClient.SqlConnection "Server=$Server;Database=$Database;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=30"
$conn.Open()
if (Test-Path $outFile) { Remove-Item $outFile }
$psi = New-Object System.Diagnostics.ProcessStartInfo $Sqlite, "-bail `"$outFile`""
$psi.UseShellExecute = $false
$psi.RedirectStandardInput = $true
$psi.StandardInputEncoding = New-Object System.Text.UTF8Encoding $false
$proc = [System.Diagnostics.Process]::Start($psi)
$writer = $proc.StandardInput
$writer.WriteLine('PRAGMA journal_mode = OFF; PRAGMA synchronous = OFF; BEGIN;')
try {
    Export-Results $conn (Get-ExecText $conn 'dbo.usp_nom_Get_Contragents' @{}) 'contragents' $writer
    $fd = $ToDate.AddMonths(-3).ToString('yyyyMMdd', $inv)
    $td = $ToDate.ToString('yyyyMMdd', $inv)
    Export-Results $conn (Get-ExecText $conn 'dbo.usp_inv_Get_Documents' @{ '@FD' = "'$fd'"; '@TD' = "'$td 23:59:59'" }) 'documents' $writer
    $writer.WriteLine('COMMIT;')
}
finally {
    $writer.Close()
    $proc.WaitForExit()
    $conn.Close()
}
if ($proc.ExitCode -ne 0) {
    Write-Host "sqlite3 failed with exit code $($proc.ExitCode)"
    exit 1
}
Write-Host "written $outFile ($((Get-Item $outFile).Length) bytes)"
