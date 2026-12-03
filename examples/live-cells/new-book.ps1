<#
.SYNOPSIS
  Makes the workbook of the "live cells" example (cells with formulas and names, and an Excel table; described
  in cells.json) in a separate Excel that does not appear on screen.
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1); the Korean texts are in cells.json.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
. (Join-Path $root 'scripts\lib\xl_core.ps1')
$def = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'cells.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
$app = Start-Xl
try {
  $app.DisplayAlerts = $false
  $wb = $app.Workbooks.Add()
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $ws = $wb.Worksheets.Item(1)
  $ws.Name = [string]$def.sheet
  foreach ($c in $def.cells) {
    $v = $c[1]
    if ($v -is [string] -and $v.StartsWith('=')) { $ws.Range([string]$c[0]).Formula = $v }
    elseif ($v -is [string]) { $ws.Range([string]$c[0]).Value2 = $v }
    else { $ws.Range([string]$c[0]).Value2 = [double]$v }
  }
  foreach ($f in $def.formats) { $ws.Range([string]$f[0]).NumberFormat = [string]$f[1] }
  foreach ($b in $def.bold) { $ws.Range([string]$b).Font.Bold = $true }
  foreach ($f in $def.fill) { $ws.Range([string]$f[0]).Interior.Color = [double]$f[1] }
  # an Excel table (it grows, sorts and filters as a whole) and names for the single cells
  foreach ($t in $def.tables) {
    # 1 = from a range of cells, 1 = the first row holds the headings
    $lo = $ws.ListObjects.Add(1, $ws.Range([string]$t[1]), [Type]::Missing, 1)
    $lo.Name = [string]$t[0]
  }
  foreach ($n in $def.names) {
    [void]$wb.Names.Add([string]$n[0], $ws.Range([string]$n[1]))
  }
  foreach ($p in $def.widths.PSObject.Properties) { $ws.Columns.Item([string]$p.Name).ColumnWidth = [double]$p.Value }
  if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
} finally {
  try { [void](Stop-Xl) } catch {}
}
