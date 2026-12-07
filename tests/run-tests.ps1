<#
.SYNOPSIS
  Builds the examples and checks, in a separate hidden Excel, that the pages really run on the sheet and stay
  on their pictures when the sheet is scrolled, zoomed, switched and closed, and that cells and pages reach
  each other. Nothing appears on screen.
  Results and screenshots: %LOCALAPPDATA%\xl-html\test
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
param([switch]$SkipBuild, [string]$Part = '')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\lib\xl_core.ps1')
Initialize-XlText 'en'   # the texts of the tool (it may say that it waits for another build)
Initialize-Console
# The scripts of the tool are started the way their users start them: with Windows PowerShell 5.1. Its place
# is the same on every Windows; the folder of the PowerShell that runs these tests ($PSHOME) has no
# powershell.exe when that is PowerShell 7.
$ps51 = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
# a link of a page that leads elsewhere opens no browser window during the tests
$env:XLHTML_NOOPEN = '1'
# -Part single | multi | mac | book | cells | compat | py | start runs only that part
function Want([string]$Name) { return (-not $Part -or $Part -eq $Name) }
$out = Join-Path (Get-XlRoot) 'test'
$shots = Join-Path $out 'shots'
New-Item -ItemType Directory -Force $shots | Out-Null
$script:Fails = 0
$script:Count = 0
$script:DomNo = 0

function Check([string]$Name, $Ok, [string]$Detail = '') {
  $script:Count++
  if ($Ok) { Say "  ok    $Name" } else { $script:Fails++; Say "  FAIL  $Name   $Detail" }
}
function Build([string[]]$BuildArgs) {
  $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $root 'scripts\html2xl.ps1')) + $BuildArgs
  $o = & $ps51 @a
  return @{ Code = $LASTEXITCODE; Text = ($o -join "`n") }
}
# How busy the graphics card of the PC is, in percent (the busiest card), and the program that uses it most.
# Busy = -1 when Windows does not tell. Two readings of the counters of Windows, 0.7 seconds apart; the
# counters have the same names in every language of Windows.
function Get-GpuBusy {
  $r = @{ Busy = -1; By = '' }
  try {
    $cat = New-Object Diagnostics.PerformanceCounterCategory('GPU Engine')
    $a = $cat.ReadCategory()['Utilization Percentage']
    Start-Sleep -Milliseconds 700
    $b = $cat.ReadCategory()['Utilization Percentage']
    $cards = @{}; $progs = @{}
    foreach ($k in $b.Keys) {
      if ($k -notmatch '^pid_(\d+)_luid_(\w+)_phys_(\d+)_eng_\d+_engtype_3D' -or -not $a.Contains($k)) { continue }
      $prog = $Matches[1]; $card = $Matches[2] + '/' + $Matches[3]
      $v = [double][Diagnostics.CounterSample]::Calculate($a[$k].Sample, $b[$k].Sample)
      $cards[$card] = [double]$cards[$card] + $v
      $progs[$prog] = [double]$progs[$prog] + $v
    }
    $max = 0.0; foreach ($v in $cards.Values) { if ($v -gt $max) { $max = $v } }
    $r.Busy = [int][Math]::Round($max)
    $top = ''; $max = 0.0; foreach ($k in $progs.Keys) { if ($progs[$k] -gt $max) { $max = $progs[$k]; $top = $k } }
    if ($top) { try { $r.By = [string](Get-Process -Id ([int]$top) -ErrorAction Stop).ProcessName } catch {} }
  } catch {}
  return $r
}
# The page engine draws with the graphics card. When another program keeps the card busy (a slide show, a
# video, a game), the pages come up late or not at all, and checks fail in rows that have nothing to do with
# the code. The tests cannot change that; they say so.
function Say-Gpu($g, [string]$When) {
  if ($g.Busy -lt 50) { return }
  $by = ''; if ($g.By) { $by = ', most of it by ' + $g.By }
  Say ("  note  the graphics card is {0} % busy {1}{2}. Pages may then not come up on the sheet in time. Close what uses it and run the tests again." -f $g.Busy, $When, $by)
}
# A number as Excel shows it on this PC. Excel writes it with the signs for thousands and decimals Windows is
# set to ("1,620,000" here, "1.620.000" on a German PC), and so does .NET.
function Num([double]$v, [string]$Format = '#,##0') { return $v.ToString($Format, [Globalization.CultureInfo]::CurrentCulture) }
# the same as a part of a pattern (-match)
function NumRx([double]$v, [string]$Format = '#,##0') { return [regex]::Escape((Num $v $Format)) }
# and as a part of a pattern for a file that is plain ASCII (every other character as \uXXXX)
function NumJs([double]$v, [string]$Format = '#,##0') { return [regex]::Escape((Js (Num $v $Format)).Trim('"')) }
function Open-Live([string]$Path) {
  $app = Start-Xl
  Start-XlWatch
  $app.DisplayAlerts = $false
  $app.AutomationSecurity = 1
  $app.EnableEvents = $true
  $wb = $app.Workbooks.Open($Path, 0, $false)
  try { $app.WindowState = -4137 } catch {}
  # what Excel itself does when a person opens the file and macros are allowed
  $wb.RunAutoMacros(1)
  return @{ App = $app; Wb = $wb; Win = $wb.Windows.Item(1) }
}
function M($x, [string]$Name, [object[]]$A = @()) { return (Invoke-XlMacro $x.App $x.Wb $Name $A) }
function Wait-State($x, [int]$n, [string]$Want = 'LIVE', [int]$Sec = 30) {
  $sw = [Diagnostics.Stopwatch]::StartNew(); $s = ''
  while ($sw.Elapsed.TotalSeconds -lt $Sec) { $s = M $x 'XlHtml_State' @($n); if ($s -eq $Want) { break }; Start-Sleep -Milliseconds 200 }
  return $s
}
function Rect([string]$s) { if ($s -match '^(-?\d+),(-?\d+),(\d+),(\d+)') { return @([int]$Matches[1], [int]$Matches[2], [int]$Matches[3], [int]$Matches[4]) }; return $null }
function Shot($x, [string]$Name) { try { [void][DeskKit.Desk]::Capture($script:XlDesk, [IntPtr][int64]$x.Win.Hwnd, (Join-Path $shots "$Name.png"), 2) } catch {} }
function Same($a, $b) { return ($a -and $b -and [Math]::Abs($a[0] - $b[0]) -le 1 -and [Math]::Abs($a[1] - $b[1]) -le 1 -and [Math]::Abs($a[2] - $b[2]) -le 1 -and [Math]::Abs($a[3] - $b[3]) -le 1) }
function Ev($x, [string]$Js, [int]$n = 1) { return [string](M $x 'XlHtml_Eval' @($n, $Js)) }
function Wait-For([scriptblock]$Test, [int]$Ms = 5000) {
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.ElapsedMilliseconds -lt $Ms) { if (& $Test) { return $true }; Start-Sleep -Milliseconds 120 }
  return [bool](& $Test)
}
# A text as a JavaScript text in plain ASCII (every other character as \uXXXX): the names of the example are
# Korean, this script is not.
function Js([string]$s) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('"')
  foreach ($ch in $s.ToCharArray()) {
    $c = [int]$ch
    if ($c -ge 32 -and $c -lt 127 -and $c -ne 34 -and $c -ne 92 -and $c -ne 60) { [void]$sb.Append($ch) } else { [void]$sb.Append('\u' + $c.ToString('X4')) }
  }
  [void]$sb.Append('"')
  return $sb.ToString()
}
# A number of the first line of the status ("pictures", "cells", "reads", "watches" ...); -1 when it is not there.
function Stat($x, [string]$Key) {
  $line = ([string](M $x 'XlHtml_Status') -split "`n")[0]
  if ($line -match (' ' + $Key + '=(\d+)')) { return [double]$Matches[1] }
  return -1
}
# How long the work of the code took, in milliseconds: @{ tick = @{N; Avg; Max}; push = ...; write = ... }
function Perf($x, [bool]$Reset = $false) {
  $s = [string](M $x 'XlHtml_Perf' @($Reset)); $o = @{}
  foreach ($m in [regex]::Matches($s, '(\w+) n=(\d+) avg=([\d.]+) max=([\d.]+)')) {
    $o[$m.Groups[1].Value] = @{ N = [int]$m.Groups[2].Value; Avg = [double]$m.Groups[3].Value; Max = [double]$m.Groups[4].Value }
  }
  return $o
}
# The macro project of a workbook file, read with the structured storage of Windows itself: the streams
# (the code of the modules decompressed), by their path.
function Get-VbaStreams([string]$Book) {
  if (-not ('OleKit.VbaProj' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $root 'scripts\cs\VbaKit.cs'))) }
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $bin = Join-Path $out ('vba-' + [Guid]::NewGuid().ToString('N') + '.bin')
  $zip = [IO.Compression.ZipFile]::OpenRead($Book)
  try {
    $e = $zip.GetEntry('xl/vbaProject.bin'); $ms = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($ms); $s.Dispose()
    [IO.File]::WriteAllBytes($bin, $ms.ToArray())
  } finally { $zip.Dispose() }
  $h = @{}
  try {
    foreach ($e in [OleKit.Cfb]::ReadAll($bin)) {
      if ($e.IsStorage) { continue }
      $d = $e.Data
      if ($e.Path -match '^VBA/' -and $e.Path -ne 'VBA/_VBA_PROJECT' -and $e.Path -notmatch '__SRP_' -and $d.Length -gt 0 -and $d[0] -eq 1) { try { $d = [OleKit.Ovba]::Decompress($d, 0) } catch {} }
      $h[$e.Path] = $d
    }
  } finally { Remove-Item -LiteralPath $bin -Force -ErrorAction SilentlyContinue }
  return $h
}
# What Excel for Mac needs of a macro project: the modules of the workbook and of every sheet are in it under
# names in plain letters, and so is everything else that names a module. '' when that is so, else what is not.
function Test-PlainModules([string]$Book, [int]$Sheets) {
  $h = Get-VbaStreams $Book
  $bad = @()
  foreach ($k in $h.Keys) { foreach ($c in $k.ToCharArray()) { if ([int]$c -gt 127) { $bad += "stream $k"; break } } }
  $p = $h['PROJECT']
  if (-not $p) { return 'no PROJECT stream' }
  foreach ($b in $p) { if ($b -gt 127) { $bad += 'PROJECT has letters outside ASCII'; break } }
  $docs = @([regex]::Matches([Text.Encoding]::ASCII.GetString($p), '(?m)^Document=(\w+)/') | ForEach-Object { $_.Groups[1].Value })
  if ($docs.Count -ne ($Sheets + 1) -or $docs[0] -ne 'ThisWorkbook') { $bad += ('document modules: ' + ($docs -join ', ')) }
  foreach ($d in $docs) { if (-not $h.ContainsKey("VBA/$d")) { $bad += "no stream for $d" } }
  return ($bad -join '; ')
}
function Read-Quiet([string]$File) { try { return [IO.File]::ReadAllText($File) } catch { return '' } }
# The sources with the branch of a Mac switched on ("#If Mac" -> "#If 1"): the folder they are written to.
function New-MacBin {
  $macSrc = Join-Path $out 'mac-src'
  New-Item -ItemType Directory -Force $macSrc | Out-Null
  foreach ($m in 'modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls') {
    $code = [IO.File]::ReadAllText((Join-Path $root "scripts\vba\$m"))
    [IO.File]::WriteAllText((Join-Path $macSrc $m), $code.Replace('#If Mac Then', '#If 1 Then'), (New-Object Text.ASCIIEncoding))
  }
  return $macSrc
}
# The page of a file as a real browser builds it (Microsoft Edge without a window); '' when Edge is not there.
function Get-BrowserDom([string]$File) {
  $edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
  if (-not $edge) { return '' }
  # a file and a browser profile of its own each time: the Edge of the call before may still hold its file and
  # its profile for a moment (a second Edge on a profile that is held ends at once, with nothing written)
  $script:DomNo++
  Get-ChildItem -LiteralPath $out -Filter 'edge-dom*.txt' -ErrorAction SilentlyContinue | ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop } catch {} }
  Get-ChildItem -LiteralPath $out -Directory -Filter 'edge-headless*' -ErrorAction SilentlyContinue | ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop } catch {} }
  $o = Join-Path $out ("edge-dom-{0}-{1}.txt" -f $PID, $script:DomNo)
  $prof = Join-Path $out ("edge-headless-{0}-{1}" -f $PID, $script:DomNo)
  $url = 'file:///' + ($File -replace '\\', '/')
  $a = @('--headless=new', '--disable-gpu', '--no-first-run', ('--user-data-dir="' + $prof + '"'), '--virtual-time-budget=4500', '--dump-dom', ('"' + $url + '"'))
  $p = Start-Process -FilePath $edge -ArgumentList $a -RedirectStandardOutput $o -RedirectStandardError (Join-Path $out 'edge-err.txt') -PassThru -WindowStyle Hidden
  # Edge hands the work to other processes of its own: the page is there when the file ends with the document
  $sw = [Diagnostics.Stopwatch]::StartNew(); $text = ''
  while ($sw.Elapsed.TotalSeconds -lt 60) {
    Start-Sleep -Milliseconds 400
    try {
      $fs = [IO.File]::Open($o, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
      try { $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $text = $sr.ReadToEnd() } finally { $fs.Dispose() }
    } catch { $text = '' }
    if ($text -match '</html>\s*$') { break }
  }
  try { if (-not $p.HasExited) { $p.Kill() } } catch {}
  # the Edge processes of this test only: they carry the profile folder of the test in their command line
  try {
    Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop | Where-Object { $_.CommandLine -like '*xl-html\test\edge-headless*' } |
      ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch {} }
  } catch {}
  return $text
}
function Open-MacBranch([string]$Path) {
  $macTmp = Join-Path $out 'mac-tmp'
  if (Test-Path -LiteralPath $macTmp) { Remove-Item -LiteralPath $macTmp -Recurse -Force }
  New-Item -ItemType Directory -Force $macTmp | Out-Null
  $env:TMPDIR = $macTmp + '\'
  try { $x = Open-Live $Path } finally { $env:TMPDIR = $null }
  $x.Tmp = $macTmp
  return $x
}

$gpu0 = Get-GpuBusy
Say-Gpu $gpu0 'at the start of the tests'

$ex = Join-Path $root 'examples'
$t1 = Join-Path $out 't1-single.xlsm'
$t2 = Join-Path $out 't2-multi.xlsm'
$book = Join-Path $out 't3-book.xlsx'
$t3 = Join-Path $out 't3-book.xlsm'
$book5 = Join-Path $out 't5-cells.xlsx'
$t5 = Join-Path $out 't5-cells.xlsm'
$t5w = Join-Path $out 't5-cells-work.xlsm'
$t7 = Join-Path $out 't7-cells-keep.xlsm'
$t8 = Join-Path $out 't8-compat.xlsm'
$t9 = Join-Path $out 't9-deep.xlsm'
try {
  if (-not $SkipBuild -and (Want 'cells')) {
    Say '== build: the page linked with cells'
    foreach ($f in $t5, $t7, $book5) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'scripts\new-book.ps1') -Spec (Join-Path $ex 'live-cells\cells.json') -Out $book5 | Out-Null
    Check 'a workbook with formulas, names and a table is there' (Test-Path -LiteralPath $book5)
    $r = Build @((Join-Path $ex 'live-cells\index.html'), '-Workbook', $book5, '-Cell', 'E2', '-Width', '560', '-Canvas', '820x600', '-Out', $t5)
    Check 'the page goes into that workbook, next to the table' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t5)) $r.Text
    $r = Build @((Join-Path $ex 'live-cells\index.html'), '-Workbook', $book5, '-Cell', 'E2', '-Width', '560', '-Canvas', '820x600', '-KeepPicture', '-Out', $t7)
    Check 'the same with -KeepPicture' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t7)) $r.Text
  }
  if (-not $SkipBuild -and -not $Part) {
    Say '== build'
    foreach ($f in $t1, $t2, $t3, $book) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
    $r = Build @((Join-Path $ex 'sales-dashboard.html'), '-Out', $t1)
    Check 'single-file page builds' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t1)) $r.Text
    $r = Build @((Join-Path $ex 'multi-file\index.html'), '-Out', $t2)
    Check 'page of several files builds' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t2)) $r.Text
    Check 'the build tells that the page loads files by script' ($r.Text -match 'fetch') $r.Text
    New-XlAnchor $book
    $r = Build @((Join-Path $ex 'multi-file'), '-Workbook', $book, '-Cell', 'xl-html!D4', '-Width', '480')
    Check 'page goes into an existing workbook at a cell' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t3)) $r.Text
    $r = Build @((Join-Path $ex 'sales-dashboard.html'), '-Workbook', $t3)
    Check 'a second page is added (new sheet)' ($r.Code -eq 0) $r.Text
    $r = Build @((Join-Path $ex 'sales-dashboard.html'), '-Workbook', $t3, '-Page', '1')
    Check 'page 1 is replaced in place' ($r.Code -eq 0) $r.Text
  }

  if (Want 'single') {
  Say '== the single-file page, as a person uses it'
  $x = Open-Live $t1
  $s = Wait-State $x 1
  Check 'runs after opening (Auto_Open)' ($s -eq 'LIVE') $s
  Start-Sleep -Milliseconds 600
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  Check 'sits exactly on its picture' (Same $box $area) "box=$box area=$area"
  Check 'page is laid out 1280 px wide' ((M $x 'XlHtml_Eval' @(1, 'window.innerWidth')) -eq '1280')
  Shot $x '1-open'

  $x.Win.ScrollRow = 8; $x.Win.ScrollColumn = 4
  Start-Sleep -Milliseconds 700
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  $pn = $x.Win.Panes.Item($x.Win.Panes.Count); $vr = $pn.VisibleRange
  $ox = [int]$pn.PointsToScreenPixelsX($vr.Left); $oy = [int]$pn.PointsToScreenPixelsY($vr.Top)
  $want = @($ox, $oy, ($area[0] + $area[2] - $ox), ($area[1] + $area[3] - $oy))
  Check 'scrolled: only the part inside the cell area shows (headings stay free)' (Same $box $want) "box=$box want=$want area=$area"
  Check 'scrolled: page keeps its layout' ((M $x 'XlHtml_Eval' @(1, 'window.innerWidth')) -eq '1280')
  Shot $x '2-scrolled'
  $x.Win.ScrollRow = 1; $x.Win.ScrollColumn = 1

  foreach ($z in 150, 60, 100) {
    $x.Win.Zoom = $z
    Start-Sleep -Milliseconds 800
    $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
    Check "zoom $z %: starts where its picture starts" ($box -and $area -and [Math]::Abs($box[0] - $area[0]) -le 1 -and [Math]::Abs($box[1] - $area[1]) -le 1 -and $box[2] -le $area[2] + 1) "box=$box area=$area"
    Check "zoom $z %: page is still laid out 1280 px wide" ((M $x 'XlHtml_Eval' @(1, 'window.innerWidth')) -eq '1280') (M $x 'XlHtml_Eval' @(1, 'window.innerWidth'))
    Shot $x "3-zoom$z"
  }

  $before = M $x 'XlHtml_Eval' @(1, 'document.getElementById("k0").textContent')
  [void](M $x 'XlHtml_Eval' @(1, 'document.querySelector("[data-q=\"2\"]").click()'))
  Start-Sleep -Milliseconds 900
  $after = M $x 'XlHtml_Eval' @(1, 'document.getElementById("k0").textContent')
  Check 'the page reacts (tab click changes the numbers)' ($before -and $after -and $before -ne $after) "$before -> $after"

  $s2 = $x.Wb.Worksheets.Add()
  Start-Sleep -Milliseconds 600
  Check 'another sheet: the page is not shown there' ((M $x 'XlHtml_Rect' @(1)) -eq '') (M $x 'XlHtml_Rect' @(1))
  Shot $x '4-other-sheet'
  $x.Wb.Worksheets.Item('HTML').Activate()
  Start-Sleep -Milliseconds 600
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  Check 'back on its sheet: shown again, in place' (Same $box $area) "box=$box area=$area"

  [void](M $x 'XlHtml_Toggle')
  Start-Sleep -Milliseconds 400
  Check 'Ctrl+Shift+H: page off, the picture shows' ((M $x 'XlHtml_Rect' @(1)) -eq '')
  Shot $x '5-paused-picture'
  [void](M $x 'XlHtml_Toggle')
  Start-Sleep -Milliseconds 900
  Check 'Ctrl+Shift+H again: page on' ((Rect (M $x 'XlHtml_Rect' @(1))) -ne $null)

  $x.Wb.Saved = $true
  $x.Wb.Close($false)
  Start-Sleep -Seconds 2
  $alive = $false; try { $alive = ($x.App.Workbooks.Count -ge 1) } catch {}
  Check 'closing the workbook while the page runs leaves Excel healthy' $alive
  $x.Wb = $x.App.Workbooks.Open($t1, 0, $false); $x.Win = $x.Wb.Windows.Item(1)
  $x.Wb.RunAutoMacros(1)
  Check 'opened again in the same Excel: runs again' ((Wait-State $x 1) -eq 'LIVE')
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)
  }

  if (Want 'multi') {
  Say '== the page of several files'
  $x = Open-Live $t2
  Check 'runs after opening' ((Wait-State $x 1) -eq 'LIVE')
  Start-Sleep -Milliseconds 1200
  $src = M $x 'XlHtml_Eval' @(1, 'document.getElementById("src").textContent')
  Check 'its script loaded the data file (served like a web server)' ($src -match 'progress\.json') $src
  $img = M $x 'XlHtml_Eval' @(1, 'document.querySelector("img").naturalWidth>0')
  Check 'its picture loaded' ($img -eq 'true') $img
  Check 'its style sheet applied' ((M $x 'XlHtml_Eval' @(1, 'getComputedStyle(document.querySelector("section")).borderRadius')) -match '14px')
  Shot $x '6-multi'
  Check 'Mac code path writes its files correctly' ((M $x 'XlHtml_SelfTest').StartsWith('OK')) (M $x 'XlHtml_SelfTest')
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch; [void](Stop-Xl)
  }

  if (Want 'mac') {
  Say '== the code a Mac runs, compiled and run here'
  # A Mac is not at hand. What can be checked on Windows: the branch of the code that only a Mac compiles is
  # switched on here ("#If Mac" -> "#If 1"), so Excel has to compile it, and everything in it that does not
  # need macOS itself runs: reading the page list, choosing the folder, decoding and writing the files with
  # the file statements of VBA. Not covered: handing the page to the browser of the Mac (popen "open").
  $macBin = New-MacBin
  $t4 = Join-Path $out 't4-macbranch.xlsm'
  Add-VbaToXlPackage $t2 $t4 $macBin
  $x = Open-MacBranch $t4
  Check 'the Mac branch compiles' ((M $x 'XlHtml_Version') -match '^\d+\.\d+\.\d+$') ((M $x 'XlHtml_Version') + ' ' + ((Get-XlDialogs) -join ' / '))
  $st = M $x 'XlHtml_Status'
  Check 'the Mac branch reads the pages and picks the temporary folder' ($st -match '\(Mac\) pages=1' -and $st.Contains($x.Tmp)) $st
  $self = M $x 'XlHtml_SelfTest'
  Check 'the Mac branch decodes and writes the page files' ($self.StartsWith('OK')) $self
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared (Mac branch)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)
  }

  if (Want 'cells') {
  Say '== the page linked with cells: Excel and the page, both ways'
  # the names of the example workbook (Korean) come from its description
  $def = [IO.File]::ReadAllText((Join-Path $ex 'live-cells\cells.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
  $nm = @{}; foreach ($n in $def.names) { $nm[[string]$n[1]] = [string]$n[0] }
  $cellOf = @{}; foreach ($c in $def.cells) { $cellOf[[string]$c[0]] = $c[1] }
  $tbl = ''; foreach ($t in $def.tables) { $tbl = [string]$t[0] }
  $hMonth = [string]$cellOf['A10']; $hAmount = [string]$cellOf['B10']; $hQuarter = [string]$cellOf['C10']
  $q2 = [string]$cellOf['C14']
  # the checks work on a copy: the part below (the way of a Mac) needs the workbook as it was built
  [IO.File]::Copy($t5, $t5w, $true)
  $x = Open-Live $t5w
  $ws = $x.Wb.Worksheets.Item(1)
  $lo = $ws.ListObjects.Item(1)
  $win = $x.Win
  $rows = 'document.querySelectorAll("#tbl tbody tr").length'
  $bars = 'document.querySelectorAll("#bars .bar").length'
  $revenue = 'document.getElementById("revenue").textContent'
  Check 'runs after opening, next to the table' ((Wait-State $x 1) -eq 'LIVE')
  Check 'the page shows a formula cell as Excel shows it' (Wait-For { (Ev $x $revenue) -match (NumRx 1620000) }) (Ev $x $revenue)
  Check 'the page knows it is linked' ((Ev $x 'xl.live') -eq 'true')
  Check 'its slider stands where the cell is' ((Ev $x 'document.getElementById("qty").value') -eq '"150"') (Ev $x 'document.getElementById("qty").value')
  Check 'a cell is a CSS variable of an element (data-xl-var)' (Wait-For { (Ev $x 'document.querySelector(".meter").style.getPropertyValue("--rate")') -eq '"0.81"' }) (Ev $x 'document.querySelector(".meter").style.getPropertyValue("--rate")')

  # a table of Excel on the page
  Check 'a table of Excel is a table of the page, with all its rows (data-xl-table)' (Wait-For { (Ev $x $rows) -eq '6' }) (Ev $x $rows)
  $js = '(function(){var h=document.querySelectorAll("#tbl thead th");return h.length===3&&h[0].textContent===' + (Js $hMonth) + '&&h[1].textContent===' + (Js $hAmount) + '&&h[2].textContent===' + (Js $hQuarter) + '})()'
  Check 'under the headings of the table' ((Ev $x $js) -eq 'true') (Ev $x 'document.querySelector("#tbl thead").textContent')
  $js = '(function(){var r=document.querySelectorAll("#tbl tbody tr")[0],td=r.cells[1],th=document.querySelectorAll("#tbl thead th")[1];return td.textContent+"|"+td.className+"|"+getComputedStyle(td).textAlign+"|"+getComputedStyle(th).textAlign+"|"+getComputedStyle(r.cells[0]).textAlign+"|"+r.__xlRow})()'
  Check 'its cells read as Excel shows them, numbers on the right' ((Ev $x $js) -match ('^"' + (NumRx 1250000) + '\|xl-num\|right\|right\|(left|start)\|11"$')) (Ev $x $js)
  Check 'the script of the page has the same rows as objects by heading (xl.table)' ((Ev $x $bars) -eq '6' -and (Ev $x 'document.querySelectorAll("#bars .bar em")[0].textContent') -match '125') (Ev $x $bars)
  Shot $x '10-cells-open'

  # Excel -> page
  $ws.Range('B3').Formula = '200'
  Check 'a cell is changed in Excel: the page shows the new result of the formula' (Wait-For { (Ev $x $revenue) -match (NumRx 2160000) }) (Ev $x $revenue)
  Check 'and its slider moved along' ((Ev $x 'document.getElementById("qty").value') -eq '"200"') (Ev $x 'document.getElementById("qty").value')
  $ws.Range('B15').Formula = '2500000'
  Check 'a changed cell of the table changes the table and the chart of the page' (Wait-For { (Ev $x 'document.querySelectorAll("#tbl tbody tr")[4].cells[1].textContent') -eq ('"' + (Num 2500000) + '"') -and (Ev $x 'document.querySelectorAll("#bars .bar em")[4].textContent') -match '250' }) (Ev $x 'document.querySelectorAll("#tbl tbody tr")[4].cells[1].textContent')

  # a filter of Excel
  [void](Ev $x ('(function(){var t=document.createElement("table");t.id="tall";t.setAttribute("data-xl-table",' + (Js $tbl) + ');t.setAttribute("data-xl-filter","off");t.style.display="none";document.body.appendChild(t);return 1})()'))
  [void]$lo.Range.AutoFilter(3, $q2)
  $rowNos = 'Array.prototype.map.call(document.querySelectorAll("#tbl tbody tr"),function(r){return r.__xlRow}).join(",")'
  Check 'a filter in Excel: the table of the page shows the rows the filter shows' (Wait-For { (Ev $x $rowNos) -eq '"14,15,16"' }) (Ev $x $rowNos)
  Check 'and the chart of the page has those rows only' (Wait-For { (Ev $x $bars) -eq '3' }) (Ev $x $bars)
  Check 'a table that asks for all rows keeps them (data-xl-filter="off")' ((Ev $x 'document.querySelectorAll("#tall tbody tr").length') -eq '6') (Ev $x 'document.querySelectorAll("#tall tbody tr").length')
  Shot $x '11-cells-filter'
  [void]$lo.Range.AutoFilter(3)
  Check 'the filter is taken away: all rows are back' (Wait-For { (Ev $x $rows) -eq '6' -and (Ev $x $bars) -eq '6' }) (Ev $x $rows)

  # page -> Excel
  [void](Ev $x '(function(){var e=document.getElementById("price");e.value="20000";e.dispatchEvent(new Event("input",{bubbles:true}));return 1})()')
  Check 'the slider is moved on the page: the cell has the new value' (Wait-For { [double]$ws.Range('B2').Value2 -eq 20000 }) ([string]$ws.Range('B2').Value2)
  Check 'Excel calculated its formula with it' ([double]$ws.Range('B5').Value2 -eq 3600000) ([string]$ws.Range('B5').Value2)
  Check 'and the result came back to the page' (Wait-For { (Ev $x $revenue) -match (NumRx 3600000) }) (Ev $x $revenue)
  [void](Ev $x '(function(){var e=document.getElementById("memo");e.value="=1+1";e.dispatchEvent(new Event("change",{bubbles:true}));return 1})()')
  Check 'a text typed on the page lands in its cell' (Wait-For { [string]$ws.Range('B8').Value2 -eq '=1+1' }) ([string]$ws.Range('B8').Value2)
  Check 'a text from a page never becomes a formula' (-not [bool]$ws.Range('B8').HasFormula)
  [void](Ev $x 'xl.set("F30:G31",[["a",1.5],[true,null]]).then(function(){return xl.get("F30:G31")}).then(function(v){window.__t=JSON.stringify(v)},function(e){window.__t="ERR "+e.message})')
  Check 'a block of values is written and read back (text, number, truth value, empty)' (Wait-For { (Ev $x 'window.__t') -eq '"[[\"a\",1.5],[true,null]]"' }) (Ev $x 'window.__t')
  Check 'the block is in the cells' ([string]$ws.Range('F30').Value2 -eq 'a' -and [double]$ws.Range('G30').Value2 -eq 1.5 -and $ws.Range('F31').Value2 -eq $true)
  [void](Ev $x 'xl.get("NoSuchSheet!A1").then(function(){window.__e="no error"},function(e){window.__e=e.message})')
  Check 'cells that do not exist: the page is told' (Wait-For { (Ev $x 'window.__e') -match 'no such cells' }) (Ev $x 'window.__e')
  [void](Ev $x 'xl.get("xlhtml_data!A1").then(function(v){window.__d="got "+v},function(e){window.__d=e.message})')
  Check 'the hidden sheet with the page files is out of reach' (Wait-For { (Ev $x 'window.__d') -match 'no such cells' }) (Ev $x 'window.__d')
  [void](Ev $x 'xl.set("F33",new Date(2026,0,15,9,30,0)).then(function(){return xl.get("F33")}).then(function(v){window.__dt=(v instanceof Date)+"|"+v.getFullYear()+"-"+(v.getMonth()+1)+"-"+v.getDate()+" "+v.getHours()+":"+v.getMinutes()},function(e){window.__dt="ERR "+e.message})')
  Check 'a date goes to a cell and comes back as a date' (Wait-For { (Ev $x 'window.__dt') -eq '"true|2026-1-15 9:30"' }) (Ev $x 'window.__dt')
  Check 'the cell holds that date' ([Math]::Abs([double]$ws.Range('F33').Value2 - 46037.3958333) -lt 0.0001) ([string]$ws.Range('F33').Value2)

  # rows for the end of a list
  $m7 = '7' + $hMonth
  $rev = [Math]::Round([double]$ws.Range('B5').Value2)
  [void](Ev $x ('(function(){document.getElementById("month").value=' + (Js $m7) + ';document.getElementById("add").click();return 1})()'))
  Check 'a button of the page adds a row to the table of Excel (xl.append): the table grows' (Wait-For { [int]$lo.ListRows.Count -eq 7 }) ([string]$lo.ListRows.Count)
  Check 'with its values under their headings' ([string]$ws.Range('A17').Value2 -eq $m7 -and [double]$ws.Range('B17').Value2 -eq $rev -and [string]$ws.Range('C17').Value2 -eq ('3' + $hQuarter)) ([string]$ws.Range('B17').Value2)
  Check 'the table and the chart of the page grew with it' (Wait-For { (Ev $x $rows) -eq '7' -and (Ev $x $bars) -eq '7' }) (Ev $x $rows)
  Check 'the page is told where the new row is' (Wait-For { (Ev $x 'document.getElementById("foot").textContent') -match 'A17:C17' }) (Ev $x 'document.getElementById("foot").textContent')
  [void](Ev $x ('xl.append(' + (Js $tbl) + ',[{' + (Js $hAmount) + ':111,' + (Js $hMonth) + ':"m8"},{' + (Js $hMonth) + ':"m9",' + (Js $hQuarter) + ':"q"}]).then(function(w){window.__ap=w},function(e){window.__ap="ERR "+e.message})'))
  Check 'several rows at once, values by heading in any order' (Wait-For { (Ev $x 'window.__ap') -eq '"A18:C19"' }) (Ev $x 'window.__ap')
  Check 'each value in its column, a column without a value left alone' ([string]$ws.Range('A18').Value2 -eq 'm8' -and [double]$ws.Range('B18').Value2 -eq 111 -and [string]$ws.Range('C18').Value2 -eq '' -and [string]$ws.Range('A19').Value2 -eq 'm9' -and [string]$ws.Range('B19').Value2 -eq '' -and [string]$ws.Range('C19').Value2 -eq 'q' -and [int]$lo.ListRows.Count -eq 9)

  # Excel's goal seek, asked for by the page
  [void](Ev $x 'document.getElementById("seek").click()')
  Check 'a button of the page lets Excel seek a goal (xl.goalSeek): Excel finds the cell value' (Wait-For { [Math]::Abs([double]$ws.Range('B5').Value2 - [double]$ws.Range('B6').Value2) -lt 1 -and [double]$ws.Range('B2').Value2 -ne 20000 }) ([string]$ws.Range('B2').Value2 + ' -> ' + [string]$ws.Range('B5').Value2)
  Check 'and the page shows the result' (Wait-For { (Ev $x $revenue) -match (NumRx 2000000) -and (Ev $x 'document.getElementById("rate").textContent') -match (NumRx 1 '0.0%') }) (Ev $x $revenue)
  [void](Ev $x 'xl.goalSeek("B5",1800000,"B2").then(function(f){window.__gs=String(f)},function(e){window.__gs="ERR "+e.message})')
  Check 'the page is told that a value was found' (Wait-For { (Ev $x 'window.__gs') -eq '"true"' -and [Math]::Abs([double]$ws.Range('B2').Value2 - 10000) -lt 0.01 }) ((Ev $x 'window.__gs') + ' ' + [string]$ws.Range('B2').Value2)
  [void](Ev $x 'document.getElementById("up").click()')
  Check 'a button of the page reads one cell and writes another (xl.get, xl.set)' (Wait-For { [double]$ws.Range('B6').Value2 -eq 2200000 }) ([string]$ws.Range('B6').Value2)

  # names and tables on another sheet
  $o = $x.Wb.Worksheets.Add([Type]::Missing, $ws)
  $o.Name = 'Other'
  $o.Range('A1').Formula = 'Name'; $o.Range('B1').Formula = 'Qty'
  $o.Range('A2').Formula = 'a'; $o.Range('B2').Formula = '1'
  $o.Range('A3').Formula = 'b'; $o.Range('B3').Formula = '2'
  $o.Range('D1').Formula = '=SUM(B2:B100)'
  [void]$x.Wb.Names.Add('OtherTotal', $o.Range('D1'))
  $o.Range('F1').Formula = 'Item'; $o.Range('G1').Formula = 'Left'
  $o.Range('F2').Formula = 'bolt'; $o.Range('G2').Formula = '40'
  $o.Range('F3').Formula = 'nut'; $o.Range('G3').Formula = '55'
  $lo2 = $o.ListObjects.Add(1, $o.Range('F1:G3'), [Type]::Missing, 1)
  $lo2.Name = 'Stock'
  $ws.Activate()
  Check 'back from a new sheet: the page runs' ((Wait-State $x 1) -eq 'LIVE')
  [void](Ev $x 'window.__ot=[];xl.watch("OtherTotal",function(v){window.__ot.push(v)});xl.table("Stock",function(r){window.__st=r.length+"|"+r.columns.join(",")+"|"+r.sheet+"|"+(r[0]?r[0].Item+r[0].Left+r[0].$row:"")});1')
  Check 'a name that means a cell of another sheet' (Wait-For { (Ev $x 'JSON.stringify(window.__ot)') -eq '"[3]"' }) (Ev $x 'JSON.stringify(window.__ot)')
  Check 'a table of another sheet, by its name' (Wait-For { (Ev $x 'window.__st') -eq '"2|Item,Left|Other|bolt402"' }) (Ev $x 'window.__st')
  $o.Range('B3').Formula = '10'
  Check 'cells of another sheet change: the page hears of it' (Wait-For { (Ev $x 'JSON.stringify(window.__ot)') -eq '"[3,11]"' }) (Ev $x 'JSON.stringify(window.__ot)')
  [void](Ev $x 'xl.append("Other!A1",["c",3]).then(function(w){window.__a2=w;return xl.append("Other!A2",{Qty:9,name:"d"})}).then(function(w){window.__a2+="|"+w;return xl.append("Other!A1",{Nope:1})}).then(function(){window.__a2+="|no error"},function(e){window.__a2+="|"+e.message})')
  Check 'rows for a list that is no table: below its last row, by position or by heading' (Wait-For { (Ev $x 'window.__a2') -match '^"A4:B4\|A5:B5\|the list has no column' }) (Ev $x 'window.__a2')
  Check 'they are in the cells, and a heading the list does not have is refused' ([string]$o.Range('A4').Value2 -eq 'c' -and [double]$o.Range('B4').Value2 -eq 3 -and [string]$o.Range('A5').Value2 -eq 'd' -and [double]$o.Range('B5').Value2 -eq 9 -and [string]$o.Range('A6').Value2 -eq '')
  Check 'the formula that adds the list up reaches the page' (Wait-For { (Ev $x 'window.__ot[window.__ot.length-1]') -eq '23' }) (Ev $x 'JSON.stringify(window.__ot)')

  # the selection, both ways
  [void]$ws.Range('A13:C13').Select()
  $js = '(function(){var r=document.querySelectorAll("#tbl tbody tr.xl-selected");return r.length+"|"+(r[0]?r[0].__xlRow:"")+"|"+document.querySelectorAll("#bars .bar")[2].className})()'
  Check 'a row is selected in Excel: the page marks it in its table and in its chart' (Wait-For { (Ev $x $js) -eq '"1|13|bar on"' }) (Ev $x $js)
  Shot $x '12-cells-selected'
  [void](Ev $x 'document.querySelectorAll("#tbl tbody tr")[1].cells[0].click()')
  Check 'a click on a row of the page selects that row in Excel' (Wait-For { [string]$x.App.Selection.Address($false, $false) -eq 'A12:C12' }) ([string]$x.App.Selection.Address($false, $false))
  [void](Ev $x 'document.querySelectorAll("#bars .bar")[3].click()')
  Check 'a click on a bar of the chart too' (Wait-For { [string]$x.App.Selection.Address($false, $false) -eq 'A14:C14' }) ([string]$x.App.Selection.Address($false, $false))
  [void](Ev $x 'window.__sel="";xl.onSelect(function(s){window.__sel=s.address+"|"+s.row+"|"+s.column+"|"+s.rows+"|"+s.columns+"|"+s.here});1')
  [void]$ws.Range('B3:C4').Select()
  Check 'the script of the page hears which cells are selected (xl.onSelect)' (Wait-For { (Ev $x 'window.__sel') -eq '"B3:C4|3|2|2|2|true"' }) (Ev $x 'window.__sel')
  [void](Ev $x 'xl.select("B3")')
  Check 'the page selects cells in Excel (xl.select)' (Wait-For { [string]$x.App.ActiveCell.Address($false, $false) -eq 'B3' }) ([string]$x.App.ActiveCell.Address($false, $false))

  # elements shown, given a class and a CSS variable by cells
  $ws.Range('A30').Formula = 'TRUE'; $ws.Range('A32').Formula = '5'; $ws.Range('A33').Formula = '0.25'; $ws.Range('A34').Formula = 'TRUE'
  [void](Ev $x '(function(){var d=document.createElement("div");d.style.display="none";d.innerHTML="<p id=\"t-show\" data-xl-show=\"A30\"></p><p id=\"t-cls\" data-xl-class=\"late:A31; big:A32\"></p><i id=\"t-var\" data-xl-var=\"--a:A33;--b:A34\"></i>";document.body.appendChild(d);return 1})()')
  $probe = '(function(){var s=document.getElementById("t-show"),c=document.getElementById("t-cls"),v=document.getElementById("t-var");return [s.hidden,c.className,v.style.getPropertyValue("--a"),v.style.getPropertyValue("--b")].join("|")})()'
  Check 'an element is shown, has a class and a CSS variable while its cells say so (data-xl-show, -class, -var)' (Wait-For { (Ev $x $probe) -eq '"false|big|0.25|1"' }) (Ev $x $probe)
  $ws.Range('A30').Formula = '0'; $ws.Range('A31').Formula = 'yes'; $ws.Range('A32').Formula = ''; $ws.Range('A33').Formula = ''
  Check 'and follows the cells when they change' (Wait-For { (Ev $x $probe) -eq '"true|late||1"' }) (Ev $x $probe)

  # what must not work
  $ws.Protect()
  [void](Ev $x 'xl.set("B6",1).then(function(){window.__p="written"},function(e){window.__p="refused: "+e.message})')
  Check 'a protected sheet: the page is told that the cell was not written' (Wait-For { (Ev $x 'window.__p') -match 'refused' }) (Ev $x 'window.__p')
  Check 'and the cell kept its value' ([double]$ws.Range('B6').Value2 -eq 2200000) ([string]$ws.Range('B6').Value2)
  $ws.Unprotect()
  # a number format changes without any event of Excel: the page hears of it a moment later
  $ws.Range('B5').NumberFormat = '0.00'
  Check 'a changed number format reaches the page too' (Wait-For { (Ev $x $revenue) -match (NumRx 1800000 '0.00') }) (Ev $x $revenue)
  Shot $x '13-cells-changed'
  $b2 = [double]$ws.Range('B2').Value2
  [void](Ev $x '(function(){var f=document.createElement("iframe");f.srcdoc="<script>try{window.chrome.webview.postMessage(\"xls\\n1\\tB2\\t1"+String.fromCharCode(31)+"1"+String.fromCharCode(30)+"n777\")}catch(e){}<\/script>";document.body.appendChild(f);return 1})()')
  Start-Sleep -Milliseconds 900
  Check 'a frame inside the page cannot write cells' ([double]$ws.Range('B2').Value2 -eq $b2) ([string]$ws.Range('B2').Value2)
  [void](Ev $x 'location.href="https://example.com/"')
  Start-Sleep -Milliseconds 1500
  Check 'a link that leads elsewhere is not loaded in the place of the page' ((Ev $x 'location.host') -match 'xlhtml\.example' -and (Ev $x 'document.getElementById("revenue")!==null') -eq 'true') (Ev $x 'location.href')
  Check 'it is handed to the browser of the PC instead' ((M $x 'XlHtml_Status') -match 'open \(not opened\) https://example\.com')
  Check 'the page watches its cells' ((Stat $x 'watches') -ge 12 -and (Stat $x 'filters') -ge 1 -and (Stat $x 'selects') -ge 1) (([string](M $x 'XlHtml_Status') -split "`n")[0])

  # another sheet and back: the link is still there
  $o.Activate()
  Start-Sleep -Milliseconds 500
  $ws.Range('B4').Formula = '0.25'
  $ws.Activate()
  Check 'changed while another sheet was shown: the page has it when its sheet is back' (Wait-For { (Ev $x 'document.getElementById("disc").value') -eq '"0.25"' }) (Ev $x 'document.getElementById("disc").value')
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  Check 'and it sits on its picture' (Same $box $area) "box=$box area=$area"
  $snapKeys = 0
  $dsh = $x.Wb.Worksheets.Item('xlhtml_data')
  for ($r = 3; $r -le 40; $r++) { if ([string]$dsh.Cells.Item($r, 1).Value2 -eq 'snap') { for ($c = 3; $c -le 60; $c++) { if ([string]$dsh.Cells.Item($r, $c).Value2) { $snapKeys++ } } } }
  Check 'the workbook carries the list of cells the page uses (for a browser)' ($snapKeys -ge 10) "$snapKeys"

  # frozen panes: the page belongs to the part of the window its picture is in
  $win.ScrollRow = 1; $win.ScrollColumn = 1
  $win.SplitRow = 1; $win.SplitColumn = 0; $win.FreezePanes = $true
  $win.Panes.Item(2).ScrollRow = 6
  Start-Sleep -Milliseconds 600
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  $pn = $win.Panes.Item(2); $edge = [int]$pn.PointsToScreenPixelsY($pn.VisibleRange.Top)
  Check 'a frozen top row: the page scrolls under it and is cut at its edge' ($box -and $area -and $area[1] -lt $edge -and [Math]::Abs($box[1] - $edge) -le 1 -and [Math]::Abs($box[0] - $area[0]) -le 1 -and ($box[1] + $box[3]) -le ($area[1] + $area[3] + 1)) "box=$box area=$area edge=$edge"
  Check 'and runs on' ((M $x 'XlHtml_State' @(1)) -eq 'LIVE' -and (Ev $x 'window.innerWidth') -eq '820') (Ev $x 'window.innerWidth')
  Shot $x '14-cells-frozen-row'
  $win.FreezePanes = $false; try { $win.Split = $false } catch {}
  $win.ScrollRow = 1; $win.ScrollColumn = 1
  $win.SplitRow = 25; $win.SplitColumn = 0; $win.FreezePanes = $true
  Start-Sleep -Milliseconds 600
  $r0 = Rect (M $x 'XlHtml_Rect' @(1))
  $win.Panes.Item(2).ScrollRow = 40
  Start-Sleep -Milliseconds 600
  $r1 = Rect (M $x 'XlHtml_Rect' @(1))
  Check 'a page in the frozen part stays where it is when the rest scrolls' ((Same $r0 $r1) -and (M $x 'XlHtml_State' @(1)) -eq 'LIVE') "before=$r0 after=$r1"
  $win.FreezePanes = $false; try { $win.Split = $false } catch {}
  $win.ScrollRow = 1; $win.ScrollColumn = 1
  $win.SplitRow = 0; $win.SplitColumn = 4; $win.FreezePanes = $true
  $win.Panes.Item(2).ScrollColumn = 7
  Start-Sleep -Milliseconds 600
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  $pn = $win.Panes.Item(2); $edge = [int]$pn.PointsToScreenPixelsX($pn.VisibleRange.Left)
  Check 'frozen columns: the page scrolls under them and is cut at their edge' ($box -and $area -and $area[0] -lt $edge -and [Math]::Abs($box[0] - $edge) -le 1 -and [Math]::Abs($box[1] - $area[1]) -le 1 -and ($box[0] + $box[2]) -le ($area[0] + $area[2] + 1)) "box=$box area=$area edge=$edge"
  Shot $x '15-cells-frozen-columns'
  $win.FreezePanes = $false; try { $win.Split = $false } catch {}
  $win.ScrollRow = 1; $win.ScrollColumn = 1
  Start-Sleep -Milliseconds 600
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  Check 'no frozen panes any more: the page sits on its picture again' (Same $box $area) "box=$box area=$area"

  # how long the work takes. The limits are several times what was measured, so that a busy PC does not fail
  # them; they are there to catch a page that makes Excel slow.
  Start-Sleep -Milliseconds 500
  [void](Perf $x $true)
  Start-Sleep -Milliseconds 3000
  $pf = Perf $x
  Check 'at rest the timer costs next to nothing' ($pf.tick -and $pf.tick.N -ge 5 -and $pf.tick.Avg -lt 5) ("tick n=" + $pf.tick.N + " avg=" + $pf.tick.Avg + " max=" + $pf.tick.Max)
  [void](Perf $x $true)
  for ($i = 0; $i -lt 20; $i++) { $ws.Range('B3').Formula = [string](300 + $i); Start-Sleep -Milliseconds 30 }
  Check 'the page has the last of 20 quick changes' (Wait-For { (Ev $x $revenue) -eq ('"' + [string]$ws.Range('B5').Text + '"') }) ((Ev $x $revenue) + ' / ' + [string]$ws.Range('B5').Text)
  $pf = Perf $x
  Check 'passing a changed cell on to the page takes a few milliseconds' ($pf.push -and $pf.push.N -ge 5 -and $pf.push.Avg -lt 15) ("push n=" + $pf.push.N + " avg=" + $pf.push.Avg + " max=" + $pf.push.Max)
  $loop = '(function(){window.__lat=[];var n=0,t0=0,stop=xl.watch("B5",function(){if(t0){window.__lat.push(Math.round(performance.now()-t0));t0=0;if(++n<12){setTimeout(go,60)}else{stop()}}});function go(){t0=performance.now();xl.set("B3",100+n)}setTimeout(go,300);return 1})()'
  [void](Ev $x $loop)
  [void](Wait-For { (Ev $x 'window.__lat.length') -eq '12' } 10000)
  $lat = @((Ev $x 'window.__lat.join(",")').Trim('"') -split ',' | Where-Object { $_ -ne '' } | ForEach-Object { [int]$_ } | Sort-Object)
  $med = 99999; if ($lat.Count -eq 12) { $med = $lat[6] }
  Check 'page -> cell -> formula -> page: the answer is back at once' ($med -lt 150) ("ms: " + ($lat -join ','))
  Say ("        (timer avg {0} ms; passing on avg {1} ms; there and back, ms: {2})" -f $pf.tick.Avg, $pf.push.Avg, ($lat -join ','))

  # a large list: 3000 rows x 6 columns on another sheet
  $big = $x.Wb.Worksheets.Add([Type]::Missing, $ws)
  $big.Name = 'Big'
  foreach ($h in @(@('A1', 'Id'), @('B1', 'Name'), @('C1', 'Qty'), @('D1', 'Price'), @('E1', 'Total'), @('F1', 'Group'))) { $big.Range($h[0]).Formula = $h[1] }
  $big.Range('A2:A3001').Formula = '=ROW()-1'
  $big.Range('B2:B3001').Formula = '="item "&(ROW()-1)'
  $big.Range('C2:C3001').Formula = '=MOD(ROW()-1,17)'
  $big.Range('D2:D3001').Formula = '=1000+ROW()-1'
  $big.Range('E2:E3001').Formula = '=C2*D2'
  $big.Range('F2:F3001').Formula = '="g"&MOD(ROW()-1,5)'
  $big.Range('D:E').NumberFormat = '#,##0'
  $ws.Activate()
  Check 'back from the sheet with the large list: the page runs' ((Wait-State $x 1) -eq 'LIVE')
  # for the code nobody is at the PC: what changes is read at once
  [void](M $x 'XlHtml_TestInput' @(100000))
  $bigRows = 'document.querySelectorAll("#bigt tbody tr").length'
  $bigC5 = 'document.querySelectorAll("#bigt tbody tr")[3].cells[2].textContent'
  [void](Ev $x '(function(){var t=document.createElement("table");t.id="bigt";t.setAttribute("data-xl-table","Big!A1");t.style.display="none";document.body.appendChild(t);return 1})()')
  $sw = [Diagnostics.Stopwatch]::StartNew()
  Check 'a list of 3000 rows is a table of the page' (Wait-For { (Ev $x $bigRows) -eq '3000' } 15000) (Ev $x $bigRows)
  $bigMs = [int]$sw.ElapsedMilliseconds
  Check 'with the numbers as Excel shows them' ((Ev $x 'document.querySelectorAll("#bigt tbody tr")[2999].cells[3].textContent') -eq ('"' + (Num 4000) + '"')) (Ev $x 'document.querySelectorAll("#bigt tbody tr")[2999].cells[3].textContent')
  # for the code the person is busy with keys and mouse all the time
  [void](M $x 'XlHtml_TestInput' @(0))
  Start-Sleep -Milliseconds 300
  $c0 = Stat $x 'cells'
  for ($i = 0; $i -lt 20; $i++) { $ws.Range('B3').Formula = [string](400 + $i); Start-Sleep -Milliseconds 30 }
  Start-Sleep -Milliseconds 300
  $c1 = Stat $x 'cells'
  Check 'a small cell changes 20 times: the large list is not read again for it' ($c0 -ge 0 -and ($c1 - $c0) -lt 30000) ("cells read: " + ($c1 - $c0))
  $c0 = Stat $x 'cells'
  $sw.Restart()
  for ($i = 0; $i -lt 6; $i++) { $big.Range('C5').Formula = [string](50 + $i); Start-Sleep -Milliseconds 30 }
  $held = [string](M $x 'XlHtml_TestInput' @(0))
  $ms = [int]$sw.ElapsedMilliseconds
  Check 'a cell of the large list changes while the person works: the list waits for a pause' ($ms -ge 1200 -or $held -match 'held=True') "$held after $ms ms"
  Check 'at most a second and a half: then the page has the newest value' (Wait-For { (Ev $x $bigC5) -eq '"55"' } 5000) (Ev $x $bigC5)
  $c1 = Stat $x 'cells'
  Check 'the list was read once or twice for the six changes, not six times' (($c1 - $c0) -ge 18000 -and ($c1 - $c0) -lt 54000) ("cells read: " + ($c1 - $c0))
  [void](M $x 'XlHtml_TestInput' @(100000))
  $big.Range('C5').Formula = '77'
  Check 'nobody at the PC: a change of the large list is on the page at once' (Wait-For { (Ev $x $bigC5) -eq '"77"' } 3000) (Ev $x $bigC5)
  [void]$big.Range('A1').AutoFilter(6, 'g2')
  Check 'a filter on the large list: the table of the page follows' (Wait-For { (Ev $x $bigRows) -eq '600' } 8000) (Ev $x $bigRows)
  [void]$big.Range('A1').AutoFilter()
  Check 'and has all rows again when the filter is gone' (Wait-For { (Ev $x $bigRows) -eq '3000' } 8000) (Ev $x $bigRows)
  [void](M $x 'XlHtml_TestInput' @(-1))
  Say ("        (3000 rows on the page after {0} ms)" -f $bigMs)

  # the still pictures (what an Excel without macros, a Mac before the click and a printout show)
  [void](Wait-For { (M $x 'XlHtml_PicState' @(1)) -match 'dirty=False new=True busy=0' } 8000)
  $p0 = Stat $x 'pictures'
  $ws.Range('B3').Formula = '321'
  Check 'cells changed: the page is drawn anew for its still picture, by itself' (Wait-For { (M $x 'XlHtml_PicState' @(1)) -match 'dirty=False new=True busy=0' } 10000) (M $x 'XlHtml_PicState' @(1))
  $x.Wb.Save()
  Start-Sleep -Milliseconds 300
  Check 'saving puts the drawing on the sheet' ((Stat $x 'pictures') -eq ($p0 + 1) -and (M $x 'XlHtml_PicState' @(1)) -match 'new=False') ("pictures=" + (Stat $x 'pictures') + ' ' + (M $x 'XlHtml_PicState' @(1)))
  Check 'the workbook is saved and the page runs on' ([bool]$x.Wb.Saved -and (M $x 'XlHtml_State' @(1)) -eq 'LIVE') (M $x 'XlHtml_State' @(1))
  $ws.Range('B3').Formula = '322'
  [void](Wait-For { (M $x 'XlHtml_PicState' @(1)) -match 'dirty=False new=True busy=0' } 10000)
  $x.Wb.Saved = $true
  # what Excel calls before it prints (no printer is used)
  [void](M $x 'XhBeforePrint')
  Check 'printing does the same, and a saved workbook stays a saved one' ((Stat $x 'pictures') -eq ($p0 + 2) -and [bool]$x.Wb.Saved) ("pictures=" + (Stat $x 'pictures') + " saved=" + $x.Wb.Saved)
  Check 'the pictures can be renewed by hand (XlHtml_UpdatePictures)' ([string](M $x 'XlHtml_UpdatePictures') -eq '1')
  $bad = @(([string](M $x 'XlHtml_Status') -split "`n") | Where-Object { $_ -match 'err=\[.+\]' })
  Check 'no page reported an error' ($bad.Count -eq 0) ($bad -join ' / ')
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared (cells)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)

  Say '== the page linked with cells, built with -KeepPicture'
  $x = Open-Live $t7
  $ws = $x.Wb.Worksheets.Item(1)
  Check 'runs after opening' ((Wait-State $x 1) -eq 'LIVE')
  Check 'the workbook carries the choice' ([string]$x.Wb.Worksheets.Item('xlhtml_data').Cells.Item(1, 5).Value2 -eq 'pic=keep')
  $ws.Range('B3').Formula = '321'
  Check 'cells and page are linked as ever' (Wait-For { (Ev $x $revenue) -match (NumRx 3466800) }) (Ev $x $revenue)
  Start-Sleep -Milliseconds 2500
  $x.Wb.Save()
  Start-Sleep -Milliseconds 300
  Check 'the still picture stays as it was built: saving does not touch it' ((Stat $x 'pictures') -eq 0 -and (M $x 'XlHtml_PicState' @(1)) -match 'new=False' -and (M $x 'XlHtml_State' @(1)) -eq 'LIVE') ("pictures=" + (Stat $x 'pictures') + ' ' + (M $x 'XlHtml_PicState' @(1)))
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared (-KeepPicture)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)

  Say '== the page linked with cells, the way a Mac opens it (in a browser)'
  $macBin = New-MacBin
  $t6 = Join-Path $out 't6-cells-macbranch.xlsm'
  Add-VbaToXlPackage $t5 $t6 $macBin
  $x = Open-MacBranch $t6
  $ws = $x.Wb.Worksheets.Item(1)
  Check 'the Mac branch compiles (with the code for the cells)' ((M $x 'XlHtml_Version') -match '^\d+\.\d+\.\d+$') ((M $x 'XlHtml_Version') + ' ' + ((Get-XlDialogs) -join ' / '))
  $entry = ([string](M $x 'XlHtml_Export' @(1))).Replace('/', '\')
  Check 'the page files are written for the browser' ($entry -and (Test-Path -LiteralPath $entry)) $entry
  $snap = Join-Path ([IO.Path]::GetDirectoryName($entry)) 'xl-snapshot.js'
  $txt = Read-Quiet $snap
  # the keys of the file: "<how>|<cells>", every character that is not plain ASCII written as \uXXXX
  $kRev = [regex]::Escape((Js ('t|' + $nm['B5'])))
  $kQty = [regex]::Escape((Js ('v|' + $nm['B3'])))
  $kTbl = [regex]::Escape((Js ('bmrf|' + $tbl)))
  Check 'with the values the cells have now, under the names the page uses' ($txt -match ($kRev + ':"1\\u001F1\\u001Es' + (NumJs 1620000)) -and $txt -match ($kQty + ':"1\\u001F1\\u001En150"')) $txt
  Check 'and with the table: its rows, and where they are' ($txt -match ($kTbl + ':"7\\u001F3\\u001F\$?A\$?10:\$?C\$?16\\u001F')) ([regex]::Match($txt, ($kTbl + ':"[^"]{0,80}')).Value)
  Check 'the file with the values is clean script text (nothing after its end)' ($txt.StartsWith('window.__xlSnapshot={') -and $txt.EndsWith('};')) ("length " + $txt.Length)
  Check 'the page file loads the values and the link script first' ([IO.File]::ReadAllText($entry) -match 'xl-snapshot\.js"></script><script src="xl-bridge\.js"></script>')
  $ws.Range('B3').Formula = '300'
  Check 'a cell changes while the page is open in the browser: the values are written again' (Wait-For { (Read-Quiet $snap) -match ($kRev + ':"1\\u001F1\\u001Es' + (NumJs 3240000)) } 4000)
  $lo = $ws.ListObjects.Item(1)
  [void]$lo.ListRows.Add()
  $ws.Range('A17').Formula = 'm7'; $ws.Range('B17').Formula = '1000000'
  Start-Sleep -Milliseconds 500
  $ws.Range('B8').Formula = 'note'
  Check 'the table grows in Excel: the file has the longer table' (Wait-For { (Read-Quiet $snap) -match ($kTbl + ':"8\\u001F3\\u001F') } 4000) ([regex]::Match((Read-Quiet $snap), ($kTbl + ':"[^"]{0,80}')).Value)
  $bp = Join-Path $out 'browser-page'
  if (Test-Path -LiteralPath $bp) { Remove-Item -LiteralPath $bp -Recurse -Force }
  Copy-Item -LiteralPath ([IO.Path]::GetDirectoryName($entry)) -Destination $bp -Recurse -Force
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared (cells, Mac branch)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)

  # The written page in a real browser, opened as a file (what "open" does on a Mac, with Edge standing in for
  # the browser of the Mac).
  $dom = Get-BrowserDom (Join-Path $bp 'index.html')
  if (-not $dom) { Say '  skip  no Microsoft Edge on this PC: the page was not opened in a browser' }
  else {
    Check 'in a browser the page shows the values of the cells' ($dom -match ('id="revenue"[^>]*>' + (NumRx 3240000)) -and $dom -match ('id="rate"[^>]*>' + (NumRx 1.62 '0.0%'))) ([regex]::Match($dom, 'id="revenue"[^>]*>[^<]*').Value)
    Check 'its table is filled from the table of Excel, numbers as Excel shows them' (([regex]::Matches($dom, '<tr class="xl-row"')).Count -eq 7 -and $dom -match ('<td class="xl-num">' + (NumRx 1250000) + '</td>')) ("rows: " + ([regex]::Matches($dom, '<tr class="xl-row"')).Count)
    Check 'its chart is drawn from the table' (([regex]::Matches($dom, 'class="bar"')).Count -eq 7) ("bars: " + ([regex]::Matches($dom, 'class="bar"')).Count)
    Check 'its gauge has the cell as a CSS variable' ($dom -match 'class="meter"[^>]*style="--rate:\s*1\.62') ([regex]::Match($dom, 'class="meter"[^>]*').Value)
    Check 'it says that it is not linked both ways there, and what needs Excel is switched off' ($dom -match 'class="badge off"[^>]*id="mode"|id="mode"[^>]*class="badge off"' -and $dom -match 'id="seek"[^>]*disabled' -and $dom -match 'id="add"[^>]*disabled') ([regex]::Match($dom, '<span[^>]*id="mode"[^>]*>').Value)
    # a page that starts with older values: it has to pick up what the file says now
    $old = [IO.File]::ReadAllText((Join-Path $bp 'index.html'), [Text.Encoding]::UTF8)
    $inject = '<script>window.__xlSnapshot={' + (Js ('t|' + $nm['B5'])) + ':"1"+String.fromCharCode(31)+"1"+String.fromCharCode(30)+"sOLD"};</script><script src="xl-bridge.js">'
    [IO.File]::WriteAllText((Join-Path $bp 'index-old.html'), $old.Replace('<script src="xl-bridge.js">', $inject), (New-Object Text.UTF8Encoding($false)))
    $dom2 = Get-BrowserDom (Join-Path $bp 'index-old.html')
    Check 'in a browser the page follows the file with the values (a cell changed in Excel)' ($dom2 -match 'data-xl-sync="\d+"' -and $dom2 -match ('id="revenue"[^>]*>' + (NumRx 3240000))) ([regex]::Match($dom2, 'id="revenue"[^>]*>[^<]*').Value)
  }

  Say '== the page linked with cells on a Windows PC without the page engine (WebView2)'
  # Such a PC is not at hand. The engine is switched off for this Excel (XLHTML_NO_ENGINE), and what is left is
  # what such a PC does: the still picture stays on the sheet, a click opens the page in the browser, with the
  # values of the cells. Not covered: a PC where the files of WebView2 are really missing.
  $env:XLHTML_NO_ENGINE = '1'
  try { $x = Open-Live $t5 } finally { $env:XLHTML_NO_ENGINE = $null }
  $s = Wait-State $x 1 'no-engine' 15
  Check 'no engine: the workbook opens and says so, without a message box' ($s -eq 'no-engine' -and (Get-XlDialogs).Count -eq 0) ($s + ' ' + ((Get-XlDialogs) -join ' / '))
  $ws = $x.Wb.Worksheets.Item(1)
  $shp = $null; try { $shp = $ws.Shapes.Item('htmlArea1') } catch {}
  Check 'no engine: the still picture of the page is on the sheet' ($shp -and [int]$shp.Visible -ne 0 -and $shp.Width -gt 100)
  $entry = [string](M $x 'XlHtml_Export' @(1))
  $snap = ''; if ($entry) { $snap = Join-Path ([IO.Path]::GetDirectoryName($entry)) 'xl-snapshot.js' }
  Check 'no engine: the page is written for the browser, with the values of the cells' ($entry -and (Test-Path -LiteralPath $entry) -and (Read-Quiet $snap) -match ($kRev + ':"1\\u001F1\\u001Es' + (NumJs 1620000))) $entry
  $ws.Range('B3').Formula = '300'
  Check 'no engine: a changed cell reaches the page that is open in the browser' (Wait-For { (Read-Quiet $snap) -match ($kRev + ':"1\\u001F1\\u001Es' + (NumJs 3240000)) } 4000)
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch
  Check 'no message box appeared (no engine)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
  [void](Stop-Xl)
  }

  if (Want 'compat') {
  Say '== a page as they are written today, given as one HTML file, in folders with other letters'
  # letters of three scripts: no code page of Windows has them all
  $odd = '' + [char]0xD55C + [char]0xAE00 + ' ' + [char]0x0E17 + [char]0x0E14 + ' ' + [char]0x05D0 + [char]0x05D1
  $cdir = Join-Path $out ('compat ' + [char]0xD3F4 + [char]0xB354)
  $cache = Join-Path $out ('compat-cache ' + $odd)
  foreach ($d in $cdir, $cache) { if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force } }
  Copy-Item -LiteralPath (Join-Path $root 'tests\pages\compat') -Destination $cdir -Recurse
  # Two files that could not be put into a workbook: a file travels as text (base64) in pieces, one piece a
  # cell, and Excel refuses a long text in a cell when it starts with "+". Here: a file whose text has "+" at
  # its start and where the pieces used to begin, and one that is "+" all through.
  $rng = New-Object Random 7
  $big = New-Object byte[] 150000; $rng.NextBytes($big)
  foreach ($i in 0, 24000, 48000, 72000, 96000) { $big[$i] = 0xF8 }
  $all = New-Object byte[] 30000
  for ($i = 0; $i -lt $all.Length; $i += 3) { $all[$i] = 0xFB; $all[$i + 1] = 0xEF; $all[$i + 2] = 0xBE }
  [IO.File]::WriteAllBytes((Join-Path $cdir 'data\big-plus.bin'), $big)
  [IO.File]::WriteAllBytes((Join-Path $cdir 'data\all-plus.bin'), $all)
  $sha = [Security.Cryptography.SHA256]::Create()
  $want = @{ 'data/big-plus.bin' = (-join ($sha.ComputeHash($big) | ForEach-Object { $_.ToString('x2') })); 'data/all-plus.bin' = (-join ($sha.ComputeHash($all) | ForEach-Object { $_.ToString('x2') })) }
  # The files of the pages go to a folder with letters outside the code page, as the folder of a user with such
  # a name is - for the build (it runs the page) and for the opening.
  $env:XLHTML_CACHE = $cache
  try {
    if (-not ($SkipBuild -and (Test-Path -LiteralPath $t8))) {
      if (Test-Path -LiteralPath $t8) { Remove-Item -LiteralPath $t8 -Force }
      $r = Build @((Join-Path $cdir 'index.html'), '-Out', $t8)
      Check 'builds, with files whose text has pieces that start with "+"' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t8)) $r.Text
      Check 'the build says that the Mac way of writing could not be tried in such a folder (and does not call it a failure)' ($r.Text -match 'not checked on this PC' -or $r.Text -match 'written with plain VBA') $r.Text
    }
    $x = Open-Live $t8
    $s = Wait-State $x 1
    $made = @(Get-ChildItem -LiteralPath $cache -Directory -Filter 'xlhtml_*' -ErrorAction SilentlyContinue)
    Check 'runs; its files are in the folder with the other letters' ($s -eq 'LIVE' -and $made.Count -ge 1 -and (Test-Path -LiteralPath (Join-Path $made[0].FullName 'index.html'))) "$s, folders: $($made.Count)"
    [void](Wait-For { (Ev $x 'String(!!(window.__r&&window.__r.finished))') -match 'true' } 12000)
    $j = (Ev $x 'JSON.stringify(window.__r||null)') -replace '\\"', '"'
    Check 'a module script: import, import() and new syntax' ($j -match '"module":true' -and $j -match '"dynamicImport":true') $j
    Check 'fetch: a JSON file, a file named through import.meta.url' ($j -match '"fetchJson":true' -and $j -match '"fetchBin":4096') $j
    Check 'a file only a script names, of a kind that used to be left behind (.vtt)' ($j -match '"fetchVtt":true') $j
    Check 'a worker runs' ($j -match '"worker":true') $j
    Check 'a style sheet with @import; pictures with a space and with Korean letters in their names' ($j -match '"css":true' -and $j -match '"imgSpace":true' -and $j -match '"imgKorean":true') $j
    Check 'the page counts as a secure one (https) and has the cells' ($j -match '"secure":true' -and $j -match '"xlLive":true') $j
    $n1 = 0; if ($j -match '"localStorage":(\d+)') { $n1 = [int]$Matches[1] }
    foreach ($f in 'data/big-plus.bin', 'data/all-plus.bin') {
      [void](Ev $x ('window.__sha("' + $f + '")'))
      [void](Wait-For { (Ev $x 'window.__shaOut') -match '[0-9a-f]{64}|ERR' } 8000)
      $got = (Ev $x 'window.__shaOut').Trim('"')
      Check "the file $f arrives in the page as it was" ($got -eq $want[$f]) $got
    }
    $self = [string](M $x 'XlHtml_SelfTest')
    Check 'the check of the Mac way: no false alarm in a folder the file statements of VBA cannot use' (-not $self.StartsWith('FAIL')) $self
    $x.Wb.Saved = $true; $x.Wb.Close($false)
    Stop-XlWatch
    Check 'no message box appeared (compat)' ((Get-XlDialogs).Count -eq 0) ((Get-XlDialogs) -join ' / ')
    [void](Stop-Xl)
    $x = Open-Live $t8
    [void](Wait-State $x 1)
    [void](Wait-For { (Ev $x 'String(!!(window.__r&&window.__r.finished))') -match 'true' } 12000)
    $j = (Ev $x 'JSON.stringify(window.__r||null)') -replace '\\"', '"'
    $n2 = 0; if ($j -match '"localStorage":(\d+)') { $n2 = [int]$Matches[1] }
    Check 'what the page kept (localStorage) is there the next time the workbook is opened' ($n1 -ge 1 -and $n2 -eq $n1 + 1) "$n1 -> $n2"
    $x.Wb.Saved = $true; $x.Wb.Close($false)
    Stop-XlWatch; [void](Stop-Xl)
  } finally { $env:XLHTML_CACHE = $null }

  Say '== a page with a file deep inside it, its folder given in the long form of a path'
  $seg = 'a-rather-long-folder-name-0123456789-0123456789-0123456789'
  $ddir = Join-Path $out 'deep'
  $dcache = Join-Path $out 'deep-cache'
  foreach ($d in $ddir, $dcache) { if (Test-Path -LiteralPath $d) { [IO.Directory]::Delete('\\?\' + $d, $true) } }
  $deepRel = "$seg/$seg/$seg/$seg/pic.svg"
  $deepDir = $ddir + '\' + (($seg, $seg, $seg, $seg) -join '\')
  $svg = '<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20"><rect width="40" height="20" fill="#2f6bff"/></svg>'
  [void][IO.Directory]::CreateDirectory('\\?\' + $deepDir)
  [IO.File]::WriteAllText('\\?\' + $deepDir + '\pic.svg', $svg)
  [IO.File]::WriteAllText((Join-Path $ddir 'near.svg'), $svg)
  [IO.File]::WriteAllText((Join-Path $ddir 'index.html'), ('<!doctype html><meta charset="utf-8"><title>deep</title><body><img id="a" src="near.svg"><img id="b" src="' + $deepRel + '">' +
    '<script>window.__r="";var a=document.getElementById("a");function f(){window.__r="near "+(a.naturalWidth>0)}if(a.complete){f()}else{a.onload=f;a.onerror=f}</script>'))
  if (-not ($SkipBuild -and (Test-Path -LiteralPath $t9))) {
    if (Test-Path -LiteralPath $t9) { Remove-Item -LiteralPath $t9 -Force }
    # \\?\C:\... is how some programs hand a path on
    $r = Build @(('\\?\' + $ddir), '-Out', $t9)
    Check 'builds from a path given in the long form' ($r.Code -eq 0 -and (Test-Path -LiteralPath $t9)) $r.Text
    Check 'the build tells that a path inside the page is long' ($r.Text -match '260') $r.Text
  }
  # a folder of its own for the page files: they are written anew, and it is plain where
  $env:XLHTML_CACHE = $dcache
  try { $x = Open-Live $t9 } finally { $env:XLHTML_CACHE = $null }
  $s = Wait-State $x 1
  Check 'the page runs (one file too deep used to stop the whole page)' ($s -eq 'LIVE') $s
  Check 'its other files load' (Wait-For { (Ev $x 'window.__r') -match 'near true' } 6000) (Ev $x 'window.__r')
  $made = @(Get-ChildItem -LiteralPath $dcache -Directory -Filter 'xlhtml_*' -ErrorAction SilentlyContinue)
  $deepFull = ''; if ($made.Count -ge 1) { $deepFull = '\\?\' + $made[0].FullName + '\' + $deepRel.Replace('/', '\') }
  Check 'the deep file was taken along and is written on this PC, under a path of 260 characters or more' ($deepFull.Length -ge 264 -and [IO.File]::Exists($deepFull)) ("length " + $deepFull.Length)
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch; [void](Stop-Xl)
  }

  if (Want 'book') {
  Say '== the existing workbook with two pages'
  $x = Open-Live $t3
  $names = @(); foreach ($s in $x.Wb.Worksheets) { $names += [string]$s.Name }
  Check 'its own sheet is still there, a sheet for the new page was added' (($names -contains 'xl-html') -and ($names -contains 'HTML')) ($names -join ',')
  $x.Wb.Worksheets.Item('xl-html').Activate()
  Check 'page 1 (replaced) runs at its cell' ((Wait-State $x 1) -eq 'LIVE')
  Start-Sleep -Milliseconds 800
  $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
  Check 'page 1 sits on its picture' (Same $box $area) "box=$box area=$area"
  Check 'page 1 is the new content' ((M $x 'XlHtml_Eval' @(1, 'document.title')) -match [string][char]0xB300) (M $x 'XlHtml_Eval' @(1, 'document.title'))
  Check 'page 1 kept its cell D4' ([string]$x.Wb.Worksheets.Item('xl-html').Shapes.Item('htmlArea1').TopLeftCell.Address($false, $false) -eq 'D4')
  Shot $x '7-book-page1'
  $x.Wb.Worksheets.Item('HTML').Activate()
  Check 'page 2 runs on its own sheet' ((Wait-State $x 2) -eq 'LIVE')
  Shot $x '8-book-page2'
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch; [void](Stop-Xl)
  }

  if (Want 'py') {
  Say '== a workbook made by the builder in Python (scripts\portable_xlsm.py, for a Mac): the same as one made here'
  $py = $null
  foreach ($n in 'python', 'python3', 'py') { if (-not $py) { $c = Get-Command $n -ErrorAction SilentlyContinue; if ($c) { $py = $c.Source } } }
  if (-not $py) { Say '  note  no Python on this PC: this part was skipped' }
  else {
  $bookP = Join-Path $out 't10-book.xlsx'; $tW = Join-Path $out 't10-win.xlsm'; $tP = Join-Path $out 't10-py.xlsm'
  foreach ($f in $bookP, $tW, $tP) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
  & $ps51 -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'scripts\new-book.ps1') -Spec (Join-Path $ex 'live-cells\cells.json') -Out $bookP | Out-Null
  $r = Build @((Join-Path $ex 'live-cells\index.html'), '-Workbook', $bookP, '-Cell', 'E2', '-Width', '560', '-Canvas', '820x600', '-Out', $tW)
  Check 'the builder of Windows makes the workbook to compare with' ($r.Code -eq 0 -and (Test-Path -LiteralPath $tW)) $r.Text
  $o = & $py (Join-Path $root 'scripts\portable_xlsm.py') (Join-Path $ex 'live-cells\index.html') --workbook $bookP --cell E2 --width 560 --canvas 820x600 --out $tP --lang en
  Check 'the builder in Python makes its workbook from the same files, without Excel' ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $tP)) ($o -join "`n")
  # the macro project, before any Excel has touched the file of the builder in Python: Windows itself reads
  # the container, and the code in it is the code of scripts\vba
  $vP = Get-VbaStreams $tP
  $diff = @()
  foreach ($k in 'VBA/ThisWorkbook', 'VBA/Sheet1', 'VBA/Sheet2', 'VBA/dir', 'PROJECT', 'PROJECTwm') { if (-not $vP.ContainsKey($k)) { $diff += "missing $k" } }
  foreach ($m in 'modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls') {
    $k = 'VBA/' + [IO.Path]::GetFileNameWithoutExtension($m)
    if (-not $vP.ContainsKey($k)) { $diff += "missing $k"; continue }
    $a = [Text.Encoding]::ASCII.GetString($vP[$k])
    $b = ([IO.File]::ReadAllText((Join-Path $root "scripts\vba\$m")) -replace "`r`n", "`n") -replace "`n", "`r`n"
    if (-not $a.EndsWith($b)) { $diff += "other code in $k" }
  }
  Check 'its macro project is read by Windows itself and holds the code of scripts\vba' ($diff.Count -eq 0) ($diff -join '; ')
  Check 'both name the modules of the workbook and the sheets in plain letters (Excel for Mac reads no others)' (-not (Test-PlainModules $tW 2) -and -not (Test-PlainModules $tP 2)) ("win: " + (Test-PlainModules $tW 2) + " | py: " + (Test-PlainModules $tP 2))
  # what the page shows: every element linked with a cell, and the rows of the table
  $digest = 'Array.from(document.querySelectorAll("[data-xl]")).map(function(e){return e.getAttribute("data-xl")+"="+(e.value||e.textContent)}).join(";")+"|rows="+document.querySelectorAll("#tbl tbody tr").length'
  $got = @{}; $boxes = @{}
  foreach ($pair in @(@('win', $tW), @('py', $tP))) {
    $app = Start-Xl
    Start-XlWatch
    # (Excel may ask here: a file it has to repair would show a question, which the watch notes and closes)
    $app.AutomationSecurity = 1
    $app.EnableEvents = $true
    $wb = $app.Workbooks.Open($pair[1], 0, $false)
    try { $app.WindowState = -4137 } catch {}
    $wb.RunAutoMacros(1)
    $x = @{ App = $app; Wb = $wb; Win = $wb.Windows.Item(1) }
    $s = Wait-State $x 1
    [void](Wait-For { (Ev $x 'document.querySelectorAll("#tbl tbody tr").length') -match '^[1-9]' } 8000)
    Start-Sleep -Milliseconds 600
    $got[$pair[0]] = Ev $x $digest
    $boxes[$pair[0]] = ((M $x 'XlHtml_Rect' @(1)) -split '\|')[0]
    if ($pair[0] -eq 'py') {
      $d = Get-XlDialogs
      Check 'Excel opens it without a question (nothing to repair)' ($d.Count -eq 0) ($d -join ' / ')
      Check 'its macros compile and answer' ((M $x 'XlHtml_Version') -match '^\d+\.\d+\.\d+$') (M $x 'XlHtml_Version')
      Check 'its page runs on the sheet' ($s -eq 'LIVE') $s
      $box = Rect (M $x 'XlHtml_Rect' @(1)); $area = Rect (M $x 'XlHtml_AreaRect' @(1))
      Check 'the page sits on its picture' (Same $box $area) "box=$box area=$area"
      $ws = $wb.Worksheets.Item(1)
      $sh = $ws.Shapes.Item('htmlArea1')
      Check 'the picture is at its cell, moves with the cells and keeps its size' ([string]$sh.TopLeftCell.Address($false, $false) -eq 'E2' -and [int]$sh.Placement -eq 2) ([string]$sh.TopLeftCell.Address($false, $false) + ' ' + [int]$sh.Placement)
      Check 'the data sheet is hidden from the list of sheets' ([int]$wb.Worksheets.Item('xlhtml_data').Visible -eq 2)
      $ws.Range('B2').Value2 = 13500
      Check 'a cell changed in Excel changes the page' (Wait-For { (Ev $x 'document.querySelector("input[data-xl]").value') -match '13500' }) (Ev $x 'document.querySelector("input[data-xl]").value')
      [void](Ev $x 'xl.set("B3", 222); 1')
      Check 'a value set on the page changes the cell' (Wait-For { [double]$ws.Range('B3').Value2 -eq 222 }) ([string]$ws.Range('B3').Value2)
      Check 'the way of a Mac (files written with plain VBA) works in it' ((M $x 'XlHtml_SelfTest').StartsWith('OK')) (M $x 'XlHtml_SelfTest')
      Shot $x '10-py-built'
      [void](M $x 'XlHtml_Stop')
      $app.DisplayAlerts = $false
      $wb.Save()
    } else { $wb.Saved = $true }
    $wb.Close($false)
    Stop-XlWatch; $app = $null; $wb = $null; $x = $null
    [void](Stop-Xl)
  }
  Check 'both workbooks show the same on the sheet' ($got['py'].Length -gt 40 -and $got['py'] -eq $got['win']) ("py=" + $got['py'] + " win=" + $got['win'])
  Check 'and at the same place of the window' ($boxes['py'] -and $boxes['py'] -eq $boxes['win']) ("py=" + $boxes['py'] + " win=" + $boxes['win'])
  # saved by Excel (the macro project is now compiled, the picture renewed): once more
  $x = Open-Live $tP
  $st = Wait-State $x 1
  Check 'after Excel saved it: opens and runs again' ($st -eq 'LIVE') ($st + ' | ' + (M $x 'XlHtml_Status'))
  Check 'and kept what was set (the cells and the page)' (Wait-For { (Ev $x 'document.querySelector("input[data-xl]").value') -match '13500' }) (Ev $x 'document.querySelector("input[data-xl]").value')
  $d = Get-XlDialogs
  Check 'still without a question of Excel' ($d.Count -eq 0) ($d -join ' / ')
  $x.Wb.Saved = $true; $x.Wb.Close($false)
  Stop-XlWatch; [void](Stop-Xl)
  # this Excel (in any language) keeps the names: it does not add modules under names of its own
  Check 'after Excel saved it, the modules still have their plain names' (-not (Test-PlainModules $tP 2)) (Test-PlainModules $tP 2)
  }
  }

  if (Want 'start') {
  Say '== the hidden Excel is ended from outside while it starts'
  # Excel itself now and then fails while it starts, and the start after such a failure asks "start in safe
  # mode?" and waits. Here the first Excel that is started is ended from outside, the way a failure of its own
  # ends it: the tool has to come up with another Excel by itself (see Start-Xl in scripts\lib\xl_core.ps1).
  $ender = [PowerShell]::Create()
  [void]$ender.AddScript({
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt 30) {
      $p = Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" | Where-Object { $_.CommandLine -like '*xl-html\hd\anchor.xlsx*' } | Select-Object -First 1
      if ($p) { Stop-Process -Id $p.ProcessId -Force; return 'ended' }
      Start-Sleep -Milliseconds 100
    }
    return 'none'
  })
  $h = $ender.BeginInvoke()
  $sw = [Diagnostics.Stopwatch]::StartNew(); $app = $null; $err = ''
  try { $app = Start-Xl } catch { $err = $_.Exception.Message }
  $took = $sw.Elapsed.TotalSeconds
  $did = [string]($ender.EndInvoke($h) -join '')
  $ender.Dispose()
  Check 'the first Excel was ended while it started' ($did -eq 'ended') $did
  $books = 0; try { $books = [int]$app.Workbooks.Count } catch {}
  Check 'the tool came up with another Excel by itself' ($books -ge 1) $err
  Check 'and that took less than a minute' ($took -lt 60) ('{0:0.0} s' -f $took)
  $app = $null
  [void](Stop-Xl)
  }
} catch {
  $script:Fails++
  $why = [string]$_.Exception.Message
  # Start-Xl waited two minutes for a build or a test run that has the hidden Excel, and that one is not done
  if ($why -eq 'XL-BUSY') { $why = 'another build or test run is still using the hidden Excel (XL-BUSY); run the tests again when it has finished' }
  Say ('  FAIL  the test run stopped: ' + $why + ' (line ' + $_.InvocationInfo.ScriptLineNumber + ')')
  $d = Get-XlDialogs; if ($d.Count -gt 0) { Say ('  Excel: ' + ($d -join ' / ')) }
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
if ($script:Fails -gt 0) {
  $gpu1 = Get-GpuBusy
  if ($gpu1.Busy -ge 50) { Say-Gpu $gpu1 'at the end of the tests' } else { Say-Gpu $gpu0 'when the tests started' }
}
Say ''
Say ("{0} checks, {1} failed. Screenshots: {2}" -f $script:Count, $script:Fails, $shots)
if ($script:Fails -gt 0) { exit 1 }
exit 0
