<#
.SYNOPSIS
  Writes assets\vbaProject.bin again: the code of the workbook (scripts\vba) as a macro project that holds
  source only. The builder in Python (scripts\portable_xlsm.py, for a Mac) puts this file into the workbook;
  Excel compiles it when the workbook is opened. Run it after every change of scripts\vba;
  tests\check-static.ps1 fails while the file is older than the sources.
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\lib\xl_core.ps1')
$out = Join-Path $root 'assets\vbaProject.bin'
# code page 1252: the sources are ASCII, and the builder gives the workbook and its sheets ASCII code names
[void](New-XlVbaProject $out '' 1252)
$sha = [Security.Cryptography.SHA256]::Create()
$lines = New-Object Collections.ArrayList
foreach ($m in 'modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls') {
  # the text with LF line ends, so that the mark is the same on every checkout
  $t = [IO.File]::ReadAllText((Join-Path $root "scripts\vba\$m")) -replace "`r`n", "`n"
  $h = -join ($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($t)) | ForEach-Object { $_.ToString('x2') })
  [void]$lines.Add("$h  $m")
}
[IO.File]::WriteAllText((Join-Path $root 'assets\vbaProject.sources.txt'), (($lines -join "`n") + "`n"), (New-Object Text.UTF8Encoding($false)))
Write-Host ("vbaProject.bin: {0} bytes" -f (Get-Item -LiteralPath $out).Length)
$lines | ForEach-Object { Write-Host $_ }
