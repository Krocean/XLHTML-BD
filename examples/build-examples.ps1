<#
.SYNOPSIS
  Builds the example workbooks of this folder again (sales-dashboard.xlsm, multi-file.xlsm, live-cells.xlsm).
  Run it after changing an example or the engine. Nothing appears on screen.
  At the end clear-info.ps1 takes the name of the Office account and the folder of this PC out of the files.
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$tool = Join-Path $root 'scripts\html2xl.ps1'
# Windows PowerShell 5.1, as the users of the tool start it ($PSHOME has no powershell.exe under PowerShell 7)
$ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$script:Fail = 0
function Run([string[]]$A) {
  & $ps -NoProfile -ExecutionPolicy Bypass -File $tool @A | Out-Host
  if ($LASTEXITCODE -ne 0) { $script:Fail++ }
}
# a page of one file, a page of several files
Run @((Join-Path $PSScriptRoot 'sales-dashboard.html'))
Run @((Join-Path $PSScriptRoot 'multi-file'))
# a page linked with the cells of a workbook: the workbook (a table with formulas) is made first
$tmp = Join-Path $env:TEMP ('xlhtml-example-' + [Guid]::NewGuid().ToString('N').Substring(0, 8) + '.xlsx')
& $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'scripts\new-book.ps1') -Spec (Join-Path $PSScriptRoot 'live-cells\cells.json') -Out $tmp | Out-Host
if (Test-Path -LiteralPath $tmp) {
  Run @((Join-Path $PSScriptRoot 'live-cells\index.html'), '-Workbook', $tmp, '-Cell', 'E2', '-Width', '560', '-Canvas', '820x600', '-Out', (Join-Path $PSScriptRoot 'live-cells.xlsm'))
  Remove-Item -LiteralPath $tmp -Force
} else { $script:Fail++ }
# the files go into a public repository: no account name, no folder of this PC in them
& $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'clear-info.ps1') | Out-Host
if ($LASTEXITCODE -ne 0) { $script:Fail++ }
exit $script:Fail
