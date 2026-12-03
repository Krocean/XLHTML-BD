<#
.SYNOPSIS
  The easy way in (html2xl.cmd): HTML files dropped on it, or picked in a dialog, go into a workbook, and the
  result opens in Excel. An Excel file dropped along with them is the workbook the page goes into.
#>
# Plain ASCII on purpose (see lib\xl_core.ps1).
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Items)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'lib\xl_core.ps1')
Initialize-Console
Initialize-XlText ''
$tool = Join-Path $PSScriptRoot 'html2xl.ps1'

$html = New-Object Collections.ArrayList
$book = ''
foreach ($i in @($Items | Where-Object { $_ -and $_.Trim() })) {
  $p = $i.Trim().Trim('"')
  if ($p -match '(?i)\.(xlsx|xlsm|xlsb|xls)$') { $book = $p } else { [void]$html.Add($p) }
}
try {
  Add-Type -AssemblyName System.Windows.Forms
  Add-Type -AssemblyName Microsoft.VisualBasic
  if ($html.Count -eq 0) {
    $d = New-Object Windows.Forms.OpenFileDialog
    $d.Title = T 'pickHtml'
    $d.Filter = 'HTML (*.html;*.htm)|*.html;*.htm|*.*|*.*'
    $d.Multiselect = $true
    if ($d.ShowDialog() -ne [Windows.Forms.DialogResult]::OK) { exit 2 }
    foreach ($f in $d.FileNames) { [void]$html.Add($f) }
    if (-not $book) {
      $a = [Windows.Forms.MessageBox]::Show((T 'askBook'), 'XLHTML-BD', [Windows.Forms.MessageBoxButtons]::YesNo, [Windows.Forms.MessageBoxIcon]::Question)
      if ($a -eq [Windows.Forms.DialogResult]::Yes) {
        $d2 = New-Object Windows.Forms.OpenFileDialog
        $d2.Title = T 'pickBook'
        $d2.Filter = 'Excel (*.xlsx;*.xlsm;*.xlsb;*.xls)|*.xlsx;*.xlsm;*.xlsb;*.xls'
        if ($d2.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) { $book = $d2.FileName }
      }
    }
  }
  $cell = ''
  if ($book) { $cell = ([string][Microsoft.VisualBasic.Interaction]::InputBox((T 'askCell'), 'XLHTML-BD', 'D2')).Trim() }
} catch {
  Say ((T 'failed') + ' ' + $_.Exception.Message)
  exit 1
}
# the result opens in Excel (not during the tests, which set XLHTML_NOOPEN)
$call = @{ Html = [string[]]$html.ToArray(); Open = ($env:XLHTML_NOOPEN -ne '1') }
if ($book) {
  $call.Workbook = $book
  if ($cell) { $call.Cell = $cell }
}
& $tool @call
exit $LASTEXITCODE
