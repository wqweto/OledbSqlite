param([Parameter(Mandatory)][string]$Path)
# marks the .debug$S/.debug$T sections of a COFF object for removal (IMAGE_SCN_LNK_REMOVE) and renames them, the
# CodeView C13 records current MSVC always emits make the VC98/VB6 LINK.EXE fail with LNK1000 under /DEBUG
$ErrorActionPreference = 'Stop'
$bytes = [IO.File]::ReadAllBytes($Path)
if ([BitConverter]::ToUInt16($bytes, 0) -ne 0x14C) {
    throw "$Path is not an x86 COFF object"
}
$count = [BitConverter]::ToUInt16($bytes, 2)
$table = 20 + [BitConverter]::ToUInt16($bytes, 16)
$marked = 0
for ($idx = 0; $idx -lt $count; $idx++) {
    $pos = $table + 40 * $idx
    $name = [Text.Encoding]::ASCII.GetString($bytes, $pos, 8).TrimEnd([char]0)
    if ($name -eq '.debug$S' -or $name -eq '.debug$T') {
        [Text.Encoding]::ASCII.GetBytes('.osqdrop').CopyTo($bytes, $pos)
        $flags = [BitConverter]::ToUInt32($bytes, $pos + 36) -bor 0x800
        [BitConverter]::GetBytes([uint32]$flags).CopyTo($bytes, $pos + 36)
        $marked++
    }
}
[IO.File]::WriteAllBytes($Path, $bytes)
"$marked debug sections dropped from $Path"
