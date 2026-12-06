<#
.SYNOPSIS
  Makes the moving picture at the top of the README (assets\demo.gif) and the picture for the repository's
  social preview (assets\social-preview.png): opens examples\live-cells.xlsm in the separate hidden Excel,
  changes a cell, moves a slider of the page, lets the page call Excel's goal seek and add a row to the table,
  and takes a picture of the Excel window after every step. What the pictures show is the real window.
  Needs ffmpeg on the PATH (only this script does). The example workbook itself is not changed.
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File tests\make-demo.ps1
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
param([string]$Out = '', [int]$GifWidth = 960, [int]$Fps = 5, [switch]$KeepFrames)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts\lib\xl_core.ps1')
Initialize-XlText 'en'   # the texts of the tool (it may say that it waits for another build)
Initialize-Console
$env:XLHTML_NOOPEN = '1'
if (-not $Out) { $Out = Join-Path $root 'assets\demo.gif' }
$ff = Get-Command ffmpeg -ErrorAction SilentlyContinue
if (-not $ff) { Say 'ffmpeg was not found on the PATH: nothing was made.'; exit 2 }
$work = New-XlWorkDir 'demo'
$frames = Join-Path $work 'frames'
New-Item -ItemType Directory -Force $frames | Out-Null
$book = Join-Path $work 'live-cells.xlsm'
[IO.File]::Copy((Join-Path $root 'examples\live-cells.xlsm'), $book, $true)
$script:No = 0

$code = 0
try {
  $app = Start-Xl
  Start-XlWatch
  $app.DisplayAlerts = $false
  $app.AutomationSecurity = 1
  $app.EnableEvents = $true
  $wb = $app.Workbooks.Open($book, 0, $false)
  # what Excel itself does when a person opens the file and macros are allowed
  $wb.RunAutoMacros(1)
  $win = $wb.Windows.Item(1)
  try { $app.WindowState = -4143; $app.Left = 0; $app.Top = 0; $app.Width = 900; $app.Height = 640 } catch {}
  $ws = $wb.ActiveSheet
  function Run-Macro([string]$Name, [object[]]$A = @()) { return (Invoke-XlMacro $app $wb $Name $A) }
  function Page([string]$Js) { return [string](Run-Macro 'XlHtml_Eval' @(1, $Js)) }
  # $Hold = how many frames the picture stays
  function Shot([int]$Hold = 1, [int]$WaitMs = 450) {
    Start-Sleep -Milliseconds $WaitMs
    $first = ''
    for ($i = 0; $i -lt $Hold; $i++) {
      $script:No++
      $file = Join-Path $frames ('f{0:000}.png' -f $script:No)
      if ($first) { [IO.File]::Copy($first, $file, $true) }
      else { [void][DeskKit.Desk]::Capture($script:XlDesk, [IntPtr][int64]$win.Hwnd, $file, 2); $first = $file }
    }
  }
  $sw = [Diagnostics.Stopwatch]::StartNew(); $state = ''
  while ($sw.Elapsed.TotalSeconds -lt 30) { $state = Run-Macro 'XlHtml_State' @(1); if ($state -eq 'LIVE') { break }; Start-Sleep -Milliseconds 200 }
  if ($state -ne 'LIVE') { throw "the page did not come up on the sheet (state: $state)" }
  [void]$ws.Range('A1').Select()
  Shot 5 1500

  # 1. Excel -> page: a cell is changed, the page follows (the formula results too)
  [void]$ws.Range('B3').Select()
  foreach ($v in 180, 210, 240, 270, 300) { $ws.Range('B3').Value2 = [double]$v; Shot 1 350 }
  Shot 3 100

  # 2. page -> Excel: a slider of the page is moved, the cell and the formulas change
  [void]$ws.Range('B2').Select()
  foreach ($v in 12500, 13000, 13500, 14000, 14500) {
    [void](Page ("(function(){var e=document.getElementById('price');e.value=$v;e.dispatchEvent(new Event('input',{bubbles:true}));e.dispatchEvent(new Event('change',{bubbles:true}));return 'ok'})()"))
    Shot 1 350
  }
  Shot 3 100

  # 3. the page asks Excel for a goal seek: which price reaches the goal?
  [void](Page "(function(){document.getElementById('seek').click();return 'ok'})()")
  Shot 5 900

  # 4. the page adds a row to the Excel table; the chart and the table of the page follow
  [void]$ws.Range('A17').Select()
  [void](Page "(function(){document.getElementById('add').click();return 'ok'})()")
  Shot 8 900

  $wb.Saved = $true
  $wb.Close($false)
  Stop-XlWatch
  [void](Stop-Xl)

  # ---- the pictures become one moving picture (a palette of its own keeps the colours of the page)
  $pattern = Join-Path $frames 'f%03d.png'
  # The title bar is cut off: it shows the name of the Office account of whoever runs this. The dark edge the
  # window has in its picture goes with it. Sizes follow the scaling of the screen (window: 900 pt wide).
  $bmp = [Drawing.Image]::FromFile((Join-Path $frames 'f001.png')); $fw = $bmp.Width; $bmp.Dispose()
  $scale = $fw / 1200.0
  $cutTop = [int][Math]::Round(33 * $scale); $cutEdge = [int][Math]::Round(7 * $scale)
  $crop = "crop=iw-$(2 * $cutEdge):ih-$($cutTop + $cutEdge):${cutEdge}:${cutTop}"
  $filter = "$crop,fps=$Fps,scale=${GifWidth}:-1:flags=lanczos,split[a][b];[a]palettegen=max_colors=160:stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=5:diff_mode=rectangle"
  & $ff.Source -y -loglevel error -framerate $Fps -i $pattern -filter_complex $filter -loop 0 $Out
  if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $Out)) { throw 'ffmpeg did not write the moving picture' }
  $social = Join-Path (Split-Path -Parent $Out) 'social-preview.png'
  $last = Join-Path $frames ('f{0:000}.png' -f $script:No)
  & $ff.Source -y -loglevel error -i $last -vf "$crop,scale=1280:640:force_original_aspect_ratio=decrease:flags=lanczos,pad=1280:640:(ow-iw)/2:(oh-ih)/2:white" -frames:v 1 $social
  Say ("Done: $Out  ({0:0} KB, $($script:No) frames)" -f ((Get-Item -LiteralPath $Out).Length / 1KB))
  if (Test-Path -LiteralPath $social) { Say "Done: $social" }
  if ($KeepFrames) { Say "Frames: $frames" } else { Remove-Item -LiteralPath $frames -Recurse -Force -ErrorAction SilentlyContinue }
} catch {
  Say ('Failed: ' + $_.Exception.Message)
  $d = Get-XlDialogs
  if ($d.Count -gt 0) { Say ('Excel: ' + ($d -join ' / ')) }
  $code = 1
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
exit $code
