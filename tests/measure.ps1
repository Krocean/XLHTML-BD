<#
.SYNOPSIS
  Measures what the tests only check against limits: how long building takes, how large the workbooks are, how
  long a workbook takes to show its page (the first time on a PC, and again), how long Excel is held up by a
  page that watches many cells, and how long a value takes from the page to the cells and back.
  Runs in the separate hidden Excel; nothing appears on screen.
  The numbers are printed and written to %LOCALAPPDATA%\xl-html\test\measure-<label>.json
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File tests\measure.ps1 -Label before
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
param([string]$Label = 'run', [int]$AssetMB = 12, [int]$Watches = 300, [switch]$SkipExamples, [switch]$SkipHeavy)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\lib\xl_core.ps1')
Initialize-XlText 'en'   # the texts of the tool (it may say that it waits for another build)
Initialize-Console
# The scripts of the tool are started the way their users start them: with Windows PowerShell 5.1. Its place
# is the same on every Windows; the folder of the PowerShell that runs this ($PSHOME) has no powershell.exe
# when that is PowerShell 7.
$ps51 = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$env:XLHTML_NOOPEN = '1'
$out = Join-Path (Get-XlRoot) 'test'
$dir = Join-Path $out 'measure'
if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
New-Item -ItemType Directory -Force $dir | Out-Null
$ex = Join-Path $root 'examples'
$res = [ordered]@{ label = $Label; when = (Get-Date -Format 's') }
$ascii = New-Object Text.ASCIIEncoding

function Build([string[]]$BuildArgs) {
  $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $root 'scripts\html2xl.ps1')) + $BuildArgs
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $o = & $ps51 @a
  return @{ Code = $LASTEXITCODE; Text = ($o -join "`n"); Sec = [Math]::Round($sw.Elapsed.TotalSeconds, 1) }
}
function M($x, [string]$Name, [object[]]$A = @()) { return (Invoke-XlMacro $x.App $x.Wb $Name $A) }
function Ev($x, [string]$Js) { return [string](M $x 'XlHtml_Eval' @(1, $Js)) }
function Wait-For([scriptblock]$Test, [int]$Ms = 5000) {
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.ElapsedMilliseconds -lt $Ms) { if (& $Test) { return $true }; Start-Sleep -Milliseconds 100 }
  return [bool](& $Test)
}
function Perf($x, [bool]$Reset = $false) {
  $s = [string](M $x 'XlHtml_Perf' @($Reset)); $o = @{}
  foreach ($m in [regex]::Matches($s, '(\w+) n=(\d+) avg=([\d.]+) max=([\d.]+)')) {
    $o[$m.Groups[1].Value] = @{ N = [int]$m.Groups[2].Value; Avg = [double]$m.Groups[3].Value; Max = [double]$m.Groups[4].Value }
  }
  return $o
}
# Opens a workbook the way a person does and tells how long the page takes: Auto = the macro that runs at
# opening (the engine, the page files, the view), Live = until the page is shown on the sheet.
function Open-Timed([string]$Path) {
  $app = Start-Xl
  Start-XlWatch
  $app.DisplayAlerts = $false
  $app.AutomationSecurity = 1
  $app.EnableEvents = $true
  $wb = $app.Workbooks.Open($Path, 0, $false)
  try { $app.WindowState = -4137 } catch {}
  $x = @{ App = $app; Wb = $wb; Win = $wb.Windows.Item(1) }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $wb.RunAutoMacros(1)
  $x.Auto = [int]$sw.ElapsedMilliseconds
  $s = ''
  while ($sw.Elapsed.TotalSeconds -lt 60) { $s = M $x 'XlHtml_State' @(1); if ($s -eq 'LIVE') { break }; Start-Sleep -Milliseconds 40 }
  $x.Live = [int]$sw.ElapsedMilliseconds
  $x.State = $s
  return $x
}
function Close-X($x) {
  try { $x.Wb.Saved = $true; $x.Wb.Close($false) } catch {}
  Stop-XlWatch
  [void](Stop-Xl)
}
function Median([int[]]$v) { $s = @($v | Sort-Object); if ($s.Count -eq 0) { return -1 }; return $s[[int][Math]::Floor($s.Count / 2)] }

try {
  # ---- 1. the examples: time to build, size of the result
  if (-not $SkipExamples) {
    Say '== building the examples'
    $b = [ordered]@{}
    $r = Build @((Join-Path $ex 'sales-dashboard.html'), '-Out', (Join-Path $dir 'sales-dashboard.xlsm'))
    $b['sales-dashboard'] = @{ sec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath (Join-Path $dir 'sales-dashboard.xlsm')).Length / 1KB) }
    $r = Build @((Join-Path $ex 'multi-file'), '-Out', (Join-Path $dir 'multi-file.xlsm'))
    $b['multi-file'] = @{ sec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath (Join-Path $dir 'multi-file.xlsm')).Length / 1KB) }
    $book = Join-Path $dir 'live-cells.xlsx'
    & $ps51 -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'scripts\new-book.ps1') -Spec (Join-Path $ex 'live-cells\cells.json') -Out $book | Out-Null
    $r = Build @((Join-Path $ex 'live-cells\index.html'), '-Workbook', $book, '-Cell', 'E2', '-Width', '560', '-Canvas', '820x600', '-Out', (Join-Path $dir 'live-cells.xlsm'))
    $b['live-cells'] = @{ sec = $r.Sec; code = $r.Code; kb = [Math]::Round((Get-Item -LiteralPath (Join-Path $dir 'live-cells.xlsm')).Length / 1KB) }
    foreach ($k in $b.Keys) { Say ("   {0,-16} built in {1,5} s   {2,5} KB   (exit {3})" -f $k, $b[$k].sec, $b[$k].kb, $b[$k].code) }
    $res.examples = $b
  }

  # ---- 2. a page with large files: build, size, the first opening on a PC (the files are written), the next
  if (-not $SkipHeavy) {
  Say ("== a page with {0} MB of files" -f $AssetMB)
  $heavy = Join-Path $dir 'heavy'
  New-Item -ItemType Directory -Force (Join-Path $heavy 'data') | Out-Null
  $rng = New-Object Random 20261204
  $parts = 3
  $hash = New-Object Collections.ArrayList
  $sha = [Security.Cryptography.SHA256]::Create()
  for ($i = 1; $i -le $parts; $i++) {
    $bytes = New-Object byte[] ([int]($AssetMB * 1MB / $parts))
    $rng.NextBytes($bytes)
    [IO.File]::WriteAllBytes((Join-Path $heavy "data\blob$i.bin"), $bytes)
    [void]$hash.Add((-join ($sha.ComputeHash($bytes) | ForEach-Object { $_.ToString('x2') })))
  }
  $html = '<!doctype html><html><head><meta charset="utf-8"><title>heavy</title></head><body><pre id="o">loading</pre><script>' +
    '(async function(){var want=' + (($hash | ForEach-Object { '"' + $_ + '"' }) -join ',' | ForEach-Object { '[' + $_ + ']' }) + ',ok=0,i,b,d,h;' +
    'for(i=1;i<=want.length;i++){b=await (await fetch("data/blob"+i+".bin")).arrayBuffer();d=new Uint8Array(await crypto.subtle.digest("SHA-256",b));' +
    'h=Array.prototype.map.call(d,function(x){return ("0"+x.toString(16)).slice(-2)}).join("");if(h===want[i-1]){ok++}}' +
    'window.__ok=ok+"/"+want.length;document.getElementById("o").textContent=window.__ok})().catch(function(e){window.__ok="ERR "+e.message})</script></body></html>'
  [IO.File]::WriteAllText((Join-Path $heavy 'index.html'), $html, $ascii)
  $heavyX = Join-Path $dir 'heavy.xlsm'
  $r = Build @($heavy, '-Out', $heavyX)
  $h = [ordered]@{ buildSec = $r.Sec; code = $r.Code }
  $res.heavy = $h
  if ($r.Code -ne 0 -or -not (Test-Path -LiteralPath $heavyX)) {
    $h.error = (($r.Text -split "`n") | Where-Object { $_.Trim() } | Select-Object -Last 1)
    Say ("   the build failed (exit {0}): {1}" -f $r.Code, $h.error)
  } else {
  $h.mb = [Math]::Round((Get-Item -LiteralPath $heavyX).Length / 1MB, 1)
  # the first opening: an empty folder for the page files
  $cache = Join-Path $dir 'cache'
  New-Item -ItemType Directory -Force $cache | Out-Null
  $env:XLHTML_CACHE = $cache
  $x = Open-Timed $heavyX
  $h.coldAutoMs = $x.Auto; $h.coldLiveMs = $x.Live; $h.state = $x.State
  [void](Wait-For { (Ev $x 'window.__ok') -match '/' } 20000)
  $h.filesIntact = (Ev $x 'window.__ok').Trim('"')
  $st = [string](M $x 'XlHtml_Status')
  if ($st -match 'files of page 1[^\n]*\((\d+) ms\)') { $h.writeFilesMs = [int]$Matches[1] }
  Close-X $x
  $x = Open-Timed $heavyX
  $h.warmAutoMs = $x.Auto; $h.warmLiveMs = $x.Live
  Close-X $x
  $env:XLHTML_CACHE = $null
  Say ("   built in {0} s, {1} MB; first opening: macro {2} ms, page shown after {3} ms; again: {4} / {5} ms; files intact: {6}" -f $h.buildSec, $h.mb, $h.coldAutoMs, $h.coldLiveMs, $h.warmAutoMs, $h.warmLiveMs, $h.filesIntact)
  }
  }

  # ---- 3. a page that watches many cells
  Say ("== a page that watches {0} cells" -f $Watches)
  $sbook = Join-Path $dir 'stress.xlsx'
  $app = Start-Xl
  try {
    $app.DisplayAlerts = $false
    $wb = $app.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Range('A1').Value2 = 5
    $ws.Range("B1:B$Watches").Formula = '=$A$1*ROW()+0.5'
    $ws.Range("B1:B$Watches").NumberFormat = '#,##0.0'
    $wb.SaveAs($sbook, 51)
    $wb.Close($false)
  } finally { try { [void](Stop-Xl) } catch {} }
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<!doctype html><html><head><meta charset="utf-8"><title>stress</title><style>body{font:11px sans-serif;margin:8px}b{display:inline-block;width:70px}</style></head><body><input id="s" type="range" min="0" max="1000" data-xl="A1"><div>')
  for ($i = 1; $i -le $Watches; $i++) { [void]$sb.Append('<b data-xl="B' + $i + '"></b>') }
  [void]$sb.Append('</div></body></html>')
  $spage = Join-Path $dir 'stress.html'
  [IO.File]::WriteAllText($spage, $sb.ToString(), $ascii)
  $stressX = Join-Path $dir 'stress.xlsm'
  $r = Build @($spage, '-Workbook', $sbook, '-Cell', 'D2', '-Out', $stressX)
  $s = [ordered]@{ buildSec = $r.Sec; code = $r.Code }
  $x = Open-Timed $stressX
  $s.liveMs = $x.Live
  $ws = $x.Wb.Worksheets.Item(1)
  $lastCell = 'document.querySelectorAll("b[data-xl]")[' + ($Watches - 1) + '].textContent'
  [void](Wait-For { (Ev $x $lastCell) -match '\d' } 10000)
  # the code takes the person as away: nothing waits for a pause
  [void](M $x 'XlHtml_TestInput' @(100000))
  Start-Sleep -Milliseconds 1500
  [void](Perf $x $true)
  Start-Sleep -Milliseconds 6000
  $pf = Perf $x
  $s.restTickAvgMs = $pf.tick.Avg; $s.restTickMaxMs = $pf.tick.Max; $s.restTicks = $pf.tick.N
  [void](Perf $x $true)
  for ($i = 0; $i -lt 30; $i++) { $ws.Range('A1').Value2 = 10 + $i; Start-Sleep -Milliseconds 60 }
  [void](Wait-For { (Ev $x $lastCell) -eq ('"' + [string]$ws.Range("B$Watches").Text + '"') } 5000)
  $pf = Perf $x
  $s.pushAvgMs = $pf.push.Avg; $s.pushMaxMs = $pf.push.Max; $s.pushes = $pf.push.N
  $s.pageHasLast = ((Ev $x $lastCell) -eq ('"' + [string]$ws.Range("B$Watches").Text + '"'))
  $loop = '(function(){window.__lat=[];var n=0,t0=0,stop=xl.watch("B' + $Watches + '",function(){if(t0){window.__lat.push(Math.round(performance.now()-t0));t0=0;if(++n<20){setTimeout(go,80)}else{stop()}}});function go(){t0=performance.now();xl.set("A1",100+n)}setTimeout(go,300);return 1})()'
  [void](Perf $x $true)
  [void](Ev $x $loop)
  [void](Wait-For { (Ev $x 'window.__lat.length') -eq '20' } 15000)
  $lat = @((Ev $x 'window.__lat.join(",")').Trim('"') -split ',' | Where-Object { $_ -ne '' } | ForEach-Object { [int]$_ })
  $pf = Perf $x
  $s.roundTripMedianMs = Median $lat; $s.roundTripMaxMs = ($lat | Measure-Object -Maximum).Maximum
  $s.writeAvgMs = $pf.write.Avg; $s.writeMaxMs = $pf.write.Max
  [void](M $x 'XlHtml_TestInput' @(-1))
  Close-X $x
  $res.stress = $s
  Say ("   at rest: a beat of the timer {0} ms on average, {1} ms at most ({2} beats)" -f $s.restTickAvgMs, $s.restTickMaxMs, $s.restTicks)
  Say ("   a cell all {0} depend on changes: passing on {1} ms on average, {2} ms at most" -f $Watches, $s.pushAvgMs, $s.pushMaxMs)
  Say ("   page -> cell -> {0} formulas -> page: median {1} ms, at most {2} ms (the write itself {3} ms on average)" -f $Watches, $s.roundTripMedianMs, $s.roundTripMaxMs, $s.writeAvgMs)
} catch {
  Say ('  the measurement stopped: ' + $_.Exception.Message + ' (line ' + $_.InvocationInfo.ScriptLineNumber + ')')
  $res.error = $_.Exception.Message
} finally {
  $env:XLHTML_CACHE = $null
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
$file = Join-Path $out ("measure-$Label.json")
[IO.File]::WriteAllText($file, ($res | ConvertTo-Json -Depth 6), $script:Utf8NoBom)
Say ''
Say "written: $file"
# a measurement that stopped is not a result: who started this script is told so
if ($res.error) { exit 1 }
exit 0
