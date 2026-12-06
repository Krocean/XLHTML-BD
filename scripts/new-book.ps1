<#
.SYNOPSIS
  Makes a workbook (.xlsx) from a description in JSON: sheets, cells with values and formulas, number formats,
  names and Excel tables. For a page that is to be linked with cells when there is no workbook yet: the result
  is what html2xl.ps1 takes as -Workbook. Runs in the separate hidden Excel; nothing appears on screen.
  The description is explained in SKILL.md ("the workbook description"); examples\live-cells\cells.json is one.
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\new-book.ps1 -Spec book.json -Out book.xlsx
#>
# Plain ASCII on purpose (see lib\xl_core.ps1).
param(
  [Parameter(Mandatory = $true)][string]$Spec,
  [Parameter(Mandatory = $true)][string]$Out,
  [string]$Lang = ''
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'lib\xl_core.ps1')
Initialize-Console
Initialize-XlText $Lang

# "#rrggbb" or the colour number of Office
function Get-SpecColor($c) {
  if ($c -is [string] -and $c.StartsWith('#') -and $c.Length -eq 7) { return [double](ConvertTo-OleColor $c) }
  return [double]$c
}
function Set-SheetFromSpec($wb, $ws, $def) {
  foreach ($c in @($def.cells)) {
    if ($null -eq $c -or $c.Count -lt 2) { continue }
    $v = $c[1]
    if ($null -eq $v) { continue }
    $r = $ws.Range([string]$c[0])
    if ($v -is [bool]) { $r.Value2 = [bool]$v }
    elseif ($v -is [string]) { if ($v.StartsWith('=')) { $r.Formula = $v } else { $r.Value2 = $v } }
    else { $r.Value2 = [double]$v }
  }
  foreach ($f in @($def.formats)) { if ($f -and $f.Count -ge 2) { $ws.Range([string]$f[0]).NumberFormat = [string]$f[1] } }
  foreach ($b in @($def.bold)) { if ($b) { $ws.Range([string]$b).Font.Bold = $true } }
  foreach ($f in @($def.fill)) { if ($f -and $f.Count -ge 2) { $ws.Range([string]$f[0]).Interior.Color = (Get-SpecColor $f[1]) } }
  # an Excel table grows, sorts and filters as a whole; a page reaches it by its name
  foreach ($t in @($def.tables)) {
    if (-not $t -or $t.Count -lt 2) { continue }
    # 1 = from a range of cells, 1 = the first row holds the headings
    $lo = $ws.ListObjects.Add(1, $ws.Range([string]$t[1]), [Type]::Missing, 1)
    $lo.Name = [string]$t[0]
  }
  # a name keeps a page linked when rows or columns are inserted later
  foreach ($n in @($def.names)) { if ($n -and $n.Count -ge 2) { [void]$wb.Names.Add([string]$n[0], $ws.Range([string]$n[1])) } }
  if ($def.widths) { foreach ($p in $def.widths.PSObject.Properties) { $ws.Columns.Item([string]$p.Name).ColumnWidth = [double]$p.Value } }
}

$code = 0
try {
  $cwd = (Get-Location).Path
  $specPath = Resolve-UserPath $Spec $cwd
  if (-not (Test-Path -LiteralPath $specPath)) { throw ('USER|' + (T 'noFile' $specPath)) }
  $def = $null
  # A description that is not UTF-8 is read in the code page of this PC: Set-Content of Windows PowerShell
  # writes that one, and the names in Korean then went into the workbook as "?" marks, with no word of it.
  $enc = [Text.Encoding]::UTF8
  try { [void](New-Object Text.UTF8Encoding($false, $true)).GetString([IO.File]::ReadAllBytes($specPath)) } catch { $enc = [Text.Encoding]::Default }
  try { $def = [IO.File]::ReadAllText($specPath, $enc) | ConvertFrom-Json } catch { throw ('USER|' + (T 'badSpec' $_.Exception.Message)) }
  if (-not $def) { throw ('USER|' + (T 'badSpec' $specPath)) }
  $sheets = @($def)
  if ($def.sheets) { $sheets = @($def.sheets) }
  $outPath = Resolve-UserPath $Out $cwd
  if ([IO.Path]::GetExtension($outPath) -ine '.xlsx') { $outPath = [IO.Path]::ChangeExtension($outPath, '.xlsx') }

  $work = New-XlWorkDir 'book'
  $stage = Join-Path $work 'book.xlsx'
  $app = Start-Xl
  Start-XlWatch
  $app.DisplayAlerts = $false
  $wb = $app.Workbooks.Add()
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  # all sheets first, so that a formula can point at a sheet that comes later
  $made = New-Object Collections.ArrayList
  for ($i = 0; $i -lt $sheets.Count; $i++) {
    if ($i -eq 0) { $ws = $wb.Worksheets.Item(1) } else { $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    if ($sheets[$i].sheet) { $ws.Name = [string]$sheets[$i].sheet }
    [void]$made.Add([string]$ws.Name)
  }
  for ($i = 0; $i -lt $sheets.Count; $i++) { Set-SheetFromSpec $wb $wb.Worksheets.Item($made[$i]) $sheets[$i] }
  $wb.Worksheets.Item(1).Activate()
  # 51 = a workbook without macros (.xlsx)
  $wb.SaveAs($stage, 51)
  $wb.Close($false)
  Stop-XlWatch
  [void](Stop-Xl)

  $final = Copy-Deliver $stage $outPath
  if (-not $final) { throw ('USER|' + (T 'deliverFail' $outPath $stage)) }
  $size = (Get-Item -LiteralPath $final).Length
  $sizeText = "$size B"
  if ($size -ge 1KB) { $sizeText = ('{0:0} KB' -f ($size / 1KB)) }
  Say (T 'done' $final $sizeText)
  if ($script:XlBackup) { Say (T 'backup' $script:XlBackup) }
} catch {
  $m = [string]$_.Exception.Message
  if ($m.StartsWith('USER|')) { $m = $m.Substring(5) }
  elseif ($m -eq 'NO-EXCEL') { $m = T 'noExcel' }
  elseif ($m -eq 'XL-TIMEOUT') { $m = T 'xlTimeout' }
  elseif ($m -eq 'XL-ENDED') { $m = T 'xlEnded' }
  elseif ($m -eq 'XL-BLOCKED') { $m = T 'xlBlocked' }
  elseif ($m -eq 'XL-BUSY') { $m = T 'xlBusy' }
  Say ((T 'failed') + ' ' + $m)
  $d = Get-XlDialogs
  if ($d.Count -gt 0) { Say ('Excel: ' + ($d -join ' / ')) }
  $code = 1
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
exit $code
