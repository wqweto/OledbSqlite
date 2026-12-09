param([Parameter(Mandatory)][string]$Path, [switch]$ExportApi)
# prepares a COFF object of current MSVC for the VC98/VB6 LINK.EXE:
# - marks the .debug$S/.debug$T sections for removal (IMAGE_SCN_LNK_REMOVE) and renames them, the CodeView C13
#   records current MSVC always emits make that LINK.EXE fail with LNK1000 under /DEBUG
# - turns the static functions into external ones, LINK.EXE writes only external symbols to the PDB as publics, so
#   without this the stack of a crash inside SQLite (its internal functions are static) shows only the nearest API
#   function. One translation unit has no two statics of the same name, a clash with another object fails the link
# - with -ExportApi adds /EXPORT directives to the .drectve section for the sqlite3_* functions and data the object
#   defines (external before the step above) under their undecorated names, stdcall as in winsqlite3.dll, so any
#   image linked with the object exports them. The new directives are appended to the end of the file
$ErrorActionPreference = 'Stop'
$bytes = [IO.File]::ReadAllBytes($Path)
if ([BitConverter]::ToUInt16($bytes, 0) -ne 0x14C) {
    throw "$Path is not an x86 COFF object"
}
#--- section headers are 40 bytes: name (8), sizes and pointers, characteristics at 36
$count = [BitConverter]::ToUInt16($bytes, 2)
$table = 20 + [BitConverter]::ToUInt16($bytes, 16)
$marked = 0
$directives = -1
for ($idx = 0; $idx -lt $count; $idx++) {
    $pos = $table + 40 * $idx
    $name = [Text.Encoding]::ASCII.GetString($bytes, $pos, 8).TrimEnd([char]0)
    if ($name -eq '.debug$S' -or $name -eq '.debug$T') {
        [Text.Encoding]::ASCII.GetBytes('.osqdrop').CopyTo($bytes, $pos)
        $flags = [BitConverter]::ToUInt32($bytes, $pos + 36) -bor 0x800
        [BitConverter]::GetBytes([uint32]$flags).CopyTo($bytes, $pos + 36)
        $marked++
    } elseif ($name -eq '.drectve') {
        $directives = $idx
    }
}
#--- symbols are 18 bytes: name (8), value (4), section (2), type (2), storage class (1), aux count (1)
$symbols = [BitConverter]::ToUInt32($bytes, 8)
$symbolCount = [BitConverter]::ToUInt32($bytes, 12)
$strings = $symbols + 18 * $symbolCount
$exports = New-Object System.Collections.Generic.List[string]
$directivesAux = -1
$promoted = 0
$idx = 0
while ($idx -lt $symbolCount) {
    $pos = $symbols + 18 * $idx
    $section = [BitConverter]::ToInt16($bytes, $pos + 12)
    $type = [BitConverter]::ToUInt16($bytes, $pos + 14)
    if ($ExportApi -and $bytes[$pos + 16] -eq 2 -and $section -gt 0) {
        #--- a long name is an offset into the string table that follows the symbols
        if ([BitConverter]::ToUInt32($bytes, $pos) -eq 0) {
            $start = $strings + [BitConverter]::ToUInt32($bytes, $pos + 4)
            $end = [Array]::IndexOf($bytes, [byte]0, $start)
            $name = [Text.Encoding]::ASCII.GetString($bytes, $start, $end - $start)
        } else {
            $name = [Text.Encoding]::ASCII.GetString($bytes, $pos, 8).TrimEnd([char]0)
        }
        if ($name -cmatch '^_(sqlite3_[a-z0-9_]+)(@\d+)?$') {
            if (($type -band 0x30) -eq 0x20) {
                $exports.Add("/EXPORT:$($Matches[1])=$name")
            } else {
                $exports.Add("/EXPORT:$($Matches[1])=$name,DATA")
            }
        }
    }
    #--- the section symbol of .drectve keeps the section length in its aux record
    if ($section -eq $directives + 1 -and $bytes[$pos + 16] -eq 3 -and $bytes[$pos + 17] -gt 0) {
        $directivesAux = $pos + 18
    }
    #--- IMAGE_SYM_CLASS_STATIC (3) defined in a section with the function type (0x20) becomes IMAGE_SYM_CLASS_EXTERNAL (2)
    if ($bytes[$pos + 16] -eq 3 -and $section -gt 0 -and ($type -band 0x30) -eq 0x20) {
        $bytes[$pos + 16] = 2
        $promoted++
    }
    $idx += 1 + $bytes[$pos + 17]
}
"$marked debug sections dropped, $promoted static functions made external in $Path"
if ($ExportApi) {
    if ($directives -lt 0 -or $exports.Count -eq 0) {
        throw "$Path has no .drectve section or no sqlite3_* API"
    }
    $pos = $table + 40 * $directives
    $size = [BitConverter]::ToUInt32($bytes, $pos + 16)
    $raw = [BitConverter]::ToUInt32($bytes, $pos + 20)
    $old = [Text.Encoding]::ASCII.GetString($bytes, $raw, $size)
    $new = [Text.Encoding]::ASCII.GetBytes($old + ' ' + (($exports | Sort-Object) -join ' ') + ' ')
    [BitConverter]::GetBytes([uint32]$new.Length).CopyTo($bytes, $pos + 16)
    [BitConverter]::GetBytes([uint32]$bytes.Length).CopyTo($bytes, $pos + 20)
    if ($directivesAux -ge 0) {
        [BitConverter]::GetBytes([uint32]$new.Length).CopyTo($bytes, $directivesAux)
    }
    $bytes = [byte[]]($bytes + $new)
    "$($exports.Count) sqlite3_* exports added to .drectve"
}
[IO.File]::WriteAllBytes($Path, $bytes)
