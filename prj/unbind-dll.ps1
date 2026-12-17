param(
    [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)]
    [string[]]$Path
)
# Removes the bound import addresses VB6 writes into a DLL or EXE after LINK (BindImage in VBA6.DLL, no switch turns
# it off). bin\OledbSqlite.dll imports KERNEL32 twice, for the VB code and for SQLite of cobj\, and the loader of
# Windows XP refreshes only the first import descriptor of a stale binding, so SQLite would call the addresses of the
# build machine and crash. Runs before signing as it drops the signature of a file it changes, an unbound file is left
# as it is
$ErrorActionPreference = 'Stop'

function Get-Int([int]$Offset) {
    return [BitConverter]::ToInt32($script:data, $Offset)
}

function Set-Int([int]$Offset, [int]$Value) {
    [BitConverter]::GetBytes($Value).CopyTo($script:data, $Offset)
}

function Get-FileOffset([int]$Rva) {
    for ($idx = 0; $idx -lt $sectionCount; $idx++) {
        $section = $sections + 40 * $idx
        $start = Get-Int ($section + 12)
        if ($Rva -ge $start -and $Rva -lt $start + (Get-Int ($section + 16))) {
            return $Rva - $start + (Get-Int ($section + 20))
        }
    }
    throw "RVA $Rva is in no section"
}

foreach ($file in $Path) {
    if (-not (Test-Path -LiteralPath $file)) {
        Write-Host "not found $file"
        continue
    }
    $file = (Resolve-Path -LiteralPath $file).ProviderPath
    $script:data = [IO.File]::ReadAllBytes($file)
    $pe = Get-Int 60
    $optional = $pe + 24
    if ([BitConverter]::ToUInt16($script:data, $optional) -ne 0x10B) {
        throw "$file is not a 32-bit image"
    }
    $sectionCount = [BitConverter]::ToUInt16($script:data, $pe + 6)
    $sections = $optional + [BitConverter]::ToUInt16($script:data, $pe + 20)
    #--- data directories: 1 imports, 4 signature (a file offset), 11 bound imports
    $importDir = $optional + 96 + 8 * 1
    $signatureDir = $optional + 96 + 8 * 4
    $boundDir = $optional + 96 + 8 * 11
    if ((Get-Int $boundDir) -eq 0) {
        Write-Host "not bound $file"
        continue
    }
    #--- the import address table gets the unbound entries of the import name table back
    $descriptor = Get-FileOffset (Get-Int $importDir)
    while ((Get-Int ($descriptor + 12)) -ne 0) {
        if ((Get-Int $descriptor) -eq 0) {
            throw "$file has no import name table to unbind from"
        }
        $names = Get-FileOffset (Get-Int $descriptor)
        $addresses = Get-FileOffset (Get-Int ($descriptor + 16))
        for ($idx = 0; (Get-Int ($names + $idx)) -ne 0; $idx += 4) {
            Set-Int ($addresses + $idx) (Get-Int ($names + $idx))
        }
        #--- TimeDateStamp and ForwarderChain
        Set-Int ($descriptor + 4) 0
        Set-Int ($descriptor + 8) 0
        $descriptor += 20
    }
    Set-Int $boundDir 0
    Set-Int ($boundDir + 4) 0
    $size = $script:data.Length
    $signature = Get-Int $signatureDir
    if ($signature -ne 0) {
        Set-Int $signatureDir 0
        Set-Int ($signatureDir + 4) 0
        $size = $signature
    }
    #--- CheckSum 0 is none, signing sets it again
    Set-Int ($optional + 64) 0
    $stream = [IO.File]::Create($file)
    try {
        $stream.Write($script:data, 0, $size)
    }
    finally {
        $stream.Close()
    }
    Write-Host "unbound $file"
}
