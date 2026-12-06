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

# html2xl.cmd hands on the command line its cmd.exe was started with. Explorer starts it as
#   cmd.exe /c ""<folder>\html2xl.cmd" <the dropped paths>"
# with quotes around a dropped path only when the path has a space: a path with "&" or "^" and no space
# (C:\R&D\page.html) is cut off or changed before the batch file gets it. The paths are read from that command
# line instead. $own = 100: cmd.exe was started for the batch file alone. The exit code tells it so, and it
# ends cmd.exe before what followed the "&" is run as a command.
$own = 0
$m = [regex]::Match([string]$env:XLHTML_CMDLINE, '(?i)^\s*(?:"[^"]*"|\S+)\s+(?:/[abd-jl-z]\S*\s+)*/c\s+""([^"]+)"(.*)"\s*$')
if ($m.Success -and $env:XLHTML_CMDFILE -and [IO.Path]::GetFileName($m.Groups[1].Value) -ieq [IO.Path]::GetFileName($env:XLHTML_CMDFILE)) {
  $dropped = @([regex]::Matches($m.Groups[2].Value, '"([^"]*)"|(\S+)') | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value })
  # Explorer hands on whole paths (C:\... or \\server\...). Anything else in that command line - "< NUL",
  # "& echo done", "> log.txt", a relative name - was written by a person or a program: cmd.exe has more to
  # do than this batch file, and what the batch file got as its arguments is right.
  if (@($dropped | Where-Object { $_ -notmatch '^(?:[A-Za-z]:\\|\\\\)[^<>|:*?]*$' }).Count -eq 0) { $own = 100; $Items = $dropped }
}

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
    if ($d.ShowDialog() -ne [Windows.Forms.DialogResult]::OK) { exit ($own + 2) }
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
  exit ($own + 1)
}
# the result opens in Excel (not during the tests, which set XLHTML_NOOPEN)
$call = @{ Html = [string[]]$html.ToArray(); Open = ($env:XLHTML_NOOPEN -ne '1') }
if ($book) {
  $call.Workbook = $book
  if ($cell) { $call.Cell = $cell }
}
& $tool @call
exit ($own + $LASTEXITCODE)
