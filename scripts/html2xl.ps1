<#
.SYNOPSIS
  Puts HTML pages into an Excel workbook (.xlsm) so that they run on the sheet (Excel on Windows) and open
  with one click in the browser (Excel for Mac). See README.md.
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File html2xl.ps1 dashboard.html
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File html2xl.ps1 dashboard.html -Workbook report.xlsx -Cell "Sheet1!H2"
#>
# Plain ASCII on purpose (see lib\xl_core.ps1).
param(
  [Parameter(Position = 0, ValueFromRemainingArguments = $true)][string[]]$Html,
  [string]$Out = '',
  [string]$Workbook = '',
  [string]$Cell = '',
  [string]$Canvas = '',
  [double]$Width = 0,
  [double]$Height = 0,
  [switch]$Fluid,
  [switch]$WholeFolder,
  [switch]$Link,
  [switch]$KeepPicture,
  [int]$Page = 0,
  [int]$SettleMs = 1500,
  [string]$Hint = '',
  [switch]$NoHint,
  [string]$Lang = '',
  [string]$Preview = '',
  [switch]$Open
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'lib\xl_core.ps1')
. (Join-Path $PSScriptRoot 'lib\bundle.ps1')
Initialize-Console
Initialize-XlText $Lang

$DataSheet = 'xlhtml_data'
$BgJs = '(function(){function p(c){var m=/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(c||"");if(!m||(m[4]!==undefined&&parseFloat(m[4])<0.5))return null;var h="#";for(var i=1;i<4;i++){h+=("0"+parseInt(m[i],10).toString(16)).slice(-2)}return h}return p(getComputedStyle(document.body).backgroundColor)||p(getComputedStyle(document.documentElement).backgroundColor)||"#ffffff"})()'

function Format-Size([long]$n) {
  if ($n -ge 1MB) { return ('{0:0.0} MB' -f ($n / 1MB)) }
  if ($n -ge 1KB) { return ('{0:0} KB' -f ($n / 1KB)) }
  return "$n B"
}
function Convert-XlError($Err) {
  $m = [string]$Err.Exception.Message
  if ($m.StartsWith('USER|')) { return $m.Substring(5) }
  if ($m.StartsWith('ACCESS-DENIED|')) { return (T 'accessDenied' $m.Substring(14) (Join-Path (Get-XlRoot) 'in')) }
  if ($m.StartsWith('NO-ENTRY|')) { return (T 'noEntry' $m.Substring(9)) }
  if ($m -eq 'NO-EXCEL') { return (T 'noExcel') }
  if ($m -eq 'XL-TIMEOUT') { return (T 'xlTimeout') }
  if ($m -eq 'XL-ENDED') { return (T 'xlEnded') }
  if ($m -eq 'XL-BLOCKED') { return (T 'xlBlocked') }
  if ($m -eq 'XL-BUSY') { return (T 'xlBusy') }
  $where = ''
  try { $where = ' (' + [IO.Path]::GetFileName($Err.InvocationInfo.ScriptName) + ':' + $Err.InvocationInfo.ScriptLineNumber + ')' } catch {}
  return $m + $where
}
function Get-LastRow($ws) { return [int]$ws.Cells.Item($ws.Rows.Count, 1).End(-4162).Row }
function Get-UniqueSheetName($wb, [string]$Base) {
  $names = @(); foreach ($s in $wb.Sheets) { $names += [string]$s.Name }
  $n = $Base; $i = 1
  while ($names -contains $n) { $i++; $n = "$Base $i" }
  return $n
}
# Cuts a long text into pieces for the cells of the data sheet. A piece is at most $Max characters and its length
# is a multiple of $Step (4 for base64: every piece can be decoded on its own).
# Excel does not take a text of more than 8191 characters that starts like a formula (+ = - @), not even in a cell
# formatted as text: it answers "insufficient memory". One piece in 64 of a base64 text starts with "+", so a file
# of some megabytes hardly ever got in. A piece therefore ends a little earlier when the next one would start
# with such a character, and a piece that has to start with one stays short.
function Split-CellText([string]$s, [int]$Max, [int]$Step) {
  $list = New-Object 'Collections.Generic.List[string]'
  $bad = '+=-@'
  $pos = 0
  while ($pos -lt $s.Length) {
    $lim = $Max
    if ($bad.IndexOf($s[$pos]) -ge 0) { $lim = [Math]::Min($Max, 8000) }
    $len = [Math]::Min($lim, $s.Length - $pos)
    if (($pos + $len) -lt $s.Length) {
      $try = $len
      for ($i = 0; $i -lt 64 -and $try -gt $Step -and $bad.IndexOf($s[$pos + $try]) -ge 0; $i++) { $try -= $Step }
      if ($bad.IndexOf($s[$pos + $try]) -lt 0) { $len = $try }
    }
    $list.Add($s.Substring($pos, $len))
    $pos += $len
  }
  return , $list
}
# Writes the rows of a page to the data sheet; returns the row of its "page" record.
function Add-PageRows($ds, [int]$n, $b, [string]$meta) {
  $r = (Get-LastRow $ds) + 1
  if ($r -lt 3) { $r = 3 }
  $pageRow = $r
  $ds.Cells.Item($r, 1).Value2 = 'page'
  $ds.Cells.Item($r, 2).Value2 = [string]$n
  $ds.Cells.Item($r, 3).Value2 = [string]$b.Title
  $ds.Cells.Item($r, 4).Value2 = $meta
  $ds.Cells.Item($r, 5).Value2 = [string]$b.Entry
  foreach ($f in $b.Files) {
    $r++
    $parts = Split-CellText ([Convert]::ToBase64String($f.Bytes)) 32000 4
    $chunks = $parts.Count
    if ($chunks -gt 16000) { throw ('USER|' + (T 'tooBig' (Format-Size $f.Bytes.Length))) }
    $ds.Cells.Item($r, 1).Value2 = 'file'
    $ds.Cells.Item($r, 2).Value2 = [string]$n
    $ds.Cells.Item($r, 3).Value2 = [string]$f.Rel
    $ds.Cells.Item($r, 4).Value2 = [string]$f.Bytes.Length
    $ds.Cells.Item($r, 5).Value2 = [string]$chunks
    for ($k = 0; $k -lt $chunks; $k++) { $ds.Cells.Item($r, 6 + $k).Value2 = $parts[$k] }
  }
  return $pageRow
}
function Wait-PageState($app, $wb, [int]$n, [int]$sec) {
  $sw = [Diagnostics.Stopwatch]::StartNew(); $s = ''
  while ($sw.Elapsed.TotalSeconds -lt $sec) {
    $s = Invoke-XlMacro $app $wb 'XlHtml_State' @($n)
    if ($s -eq 'LIVE' -or $s -eq 'no-engine' -or $s -eq 'failed' -or $s.StartsWith('RUN ')) { break }
    Start-Sleep -Milliseconds 200
  }
  return $s
}
# Shows the sheet of a page with the page at the top left of the window.
function Show-Page($app, $wb, $p) {
  $ws = $wb.Worksheets.Item($p.Sheet)
  $ws.Activate()
  $shape = $ws.Shapes.Item("htmlArea$($p.N)")
  [void]$app.Goto($shape.TopLeftCell, $true)
  return $ws
}

$code = 0
try {
  $list = @($Html | Where-Object { $_ -and $_.Trim() })
  if ($list.Count -eq 0) { Say (T 'usage'); exit 2 }
  $cwd = (Get-Location).Path

  # ---- 1. the pages
  Say (T 'step1')
  $pages = New-Object Collections.ArrayList
  foreach ($h in $list) {
    $src = $h.Trim().Trim('"')
    if ($src -notmatch '^(?i)https?://') {
      $src = Resolve-UserPath $src $cwd
      if (-not (Test-Path -LiteralPath $src)) { throw ('USER|' + (T 'noFile' $src)) }
    }
    $b = Get-XlBundle -Path $src -WholeFolder:$WholeFolder -Link:$Link
    if ($b.Bytes -gt 200MB) { throw ('USER|' + (T 'tooBig' (Format-Size $b.Bytes))) }
    [void]$pages.Add($b)
    if ($b.Kind -eq 'url') { Say ('  ' + (T 'pageUrl' $b.Title)) } else { Say ('  ' + (T 'pageRead' $b.Title $b.Files.Count (Format-Size $b.Bytes))) }
  }
  $cw = 1280; $ch = 720
  if ($Canvas) {
    if ($Canvas -match '^\s*(\d{2,5})\s*[xX*,]\s*(\d{2,5})\s*$') { $cw = [int]$Matches[1]; $ch = [int]$Matches[2] } else { throw ('USER|' + (T 'badCanvas' $Canvas)) }
  }
  if ($Fluid) { $cw = 0; $ch = 0 }
  $bookPath = $null
  if ($Workbook) {
    $bookPath = Resolve-UserPath $Workbook $cwd
    if (-not (Test-Path -LiteralPath $bookPath)) { throw ('USER|' + (T 'noFile' $bookPath)) }
  }
  if ($Page -gt 0 -and (-not $bookPath -or $pages.Count -ne 1)) { throw ('USER|' + (T 'pageNeedsBook')) }
  if ($Out) { $outPath = Resolve-UserPath $Out $cwd }
  elseif ($bookPath) { $outPath = $bookPath }
  elseif ($pages[0].Kind -eq 'url') { $outPath = Join-Path $cwd 'web-page.xlsm' }
  elseif (Test-Path -LiteralPath $pages[0].Source -PathType Container) { $outPath = $pages[0].Root + '.xlsm' }
  else { $outPath = $pages[0].Source }
  if ([IO.Path]::GetExtension($outPath) -ine '.xlsm') { $outPath = [IO.Path]::ChangeExtension($outPath, '.xlsm') }
  $cells = @(); if ($Cell) { $cells = @($Cell -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
  foreach ($c in $cells) { if ($c -notmatch '^(?:.+!)?\$?[A-Za-z]{1,3}\$?\d{1,7}$') { throw ('USER|' + (T 'badCell' $c)) } }

  # ---- 2. the hidden Excel
  $work = New-XlWorkDir 'build'
  $vba = Join-Path $work 'vbaProject.bin'
  [void](New-XlVbaProject $vba)
  Say (T 'step2')
  # the hidden Excel opens no browser window on the person's screen (a link of a page that leads elsewhere)
  $env:XLHTML_NOOPEN = '1'
  $app = Start-Xl
  Start-XlWatch
  $app.DisplayAlerts = $false
  $app.EnableEvents = $false

  # ---- 3. the workbook: data sheet, a place holder for every page
  Say (T 'step3')
  $isNewBook = $true
  if ($bookPath) {
    $isNewBook = $false
    $copy = Join-Path $work ('in' + [IO.Path]::GetExtension($bookPath).ToLowerInvariant())
    [IO.File]::WriteAllBytes($copy, (Read-XlBytes $bookPath))
    # the workbook of the user is opened with every macro switched off
    $app.AutomationSecurity = 3
    $wb = $app.Workbooks.Open($copy, 0, $false)
  } else {
    $wb = $app.Workbooks.Add()
  }
  $win = $wb.Windows.Item(1)
  $ds = $null
  foreach ($s in $wb.Worksheets) { if ([string]$s.Name -eq $DataSheet) { $ds = $s } }
  $hasVba = $false; try { $hasVba = [bool]$wb.HasVBProject } catch {}
  if ($hasVba -and -not $ds) { throw ('USER|' + (T 'foreignMacros')) }
  $startSheet = $wb.ActiveSheet
  $docId = ''
  $existing = @{}
  if ($ds) {
    $docId = [string]$ds.Cells.Item(1, 4).Value2
    $last = Get-LastRow $ds
    for ($r = 3; $r -le $last; $r++) {
      if ([string]$ds.Cells.Item($r, 1).Value2 -eq 'page') { $existing[[int][string]$ds.Cells.Item($r, 2).Value2] = [string]$ds.Cells.Item($r, 4).Value2 }
    }
  } else {
    $ds = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $ds.Name = $DataSheet
    $ds.Cells.NumberFormat = '@'
    $ds.Cells.Item(1, 1).Value2 = 'xl-html'
    $ds.Cells.Item(1, 2).Value2 = '1'
    $startSheet.Activate()
  }
  if (-not $docId) { $docId = [Guid]::NewGuid().ToString('N').Substring(0, 8); $ds.Cells.Item(1, 4).Value2 = $docId }
  # options of the workbook: "pic=keep" = the still pictures stay as they are built (not renewed when saving)
  if ($KeepPicture) { $ds.Cells.Item(1, 5).Value2 = 'pic=keep' }
  # the script that links the pages with the cells travels in the workbook (row 2 of the data sheet)
  $bridge = Get-XlBridgeText
  [void]$ds.Range($ds.Cells.Item(2, 1), $ds.Cells.Item(2, 60)).ClearContents()
  $ds.Cells.Item(2, 1).Value2 = 'asset'
  $ds.Cells.Item(2, 2).Value2 = 'bridge'
  $parts = Split-CellText $bridge 30000 1
  for ($k = 0; $k -lt $parts.Count; $k++) { $ds.Cells.Item(2, 3 + $k).Value2 = $parts[$k] }

  $homeSheet = $null       # the sheet pages go to when no cell names one
  $new = New-Object Collections.ArrayList
  $prev = $null
  for ($i = 0; $i -lt $pages.Count; $i++) {
    $b = $pages[$i]
    $n = 1; foreach ($k in $existing.Keys) { if ($k -ge $n) { $n = $k + 1 } }
    foreach ($q in $new) { if ($q.N -ge $n) { $n = $q.N + 1 } }
    $pcw = $cw; $pch = $ch
    $areaW = $Width; $areaH = $Height
    $ws = $null; $left = $null; $top = $null
    if ($Page -gt 0) {
      $n = $Page
      # the page that is replaced: its place and size stay (unless the call says otherwise)
      foreach ($s in $wb.Worksheets) {
        $old = $null; try { $old = $s.Shapes.Item("htmlArea$n") } catch {}
        if ($old) {
          if ($cells.Count -eq 0) { $ws = $s; $left = [double]$old.Left; $top = [double]$old.Top }
          if ($areaW -le 0) { $areaW = [double]$old.Width; if ($areaH -le 0) { $areaH = [double]$old.Height } }
          $old.Delete()
        }
      }
      if ($existing.ContainsKey($n)) {
        if (-not $Canvas -and -not $Fluid -and $existing[$n] -match 'cw=(\d+);ch=(\d+)') { $pcw = [int]$Matches[1]; $pch = [int]$Matches[2] }
        for ($r = (Get-LastRow $ds); $r -ge 3; $r--) { if ([string]$ds.Cells.Item($r, 2).Value2 -eq [string]$n) { [void]$ds.Rows.Item($r).Delete() } }
      }
    }
    if ($areaW -le 0) { $areaW = 720 }
    if ($areaH -le 0) { if ($pcw -gt 0) { $areaH = [Math]::Round($areaW * $pch / $pcw, 2) } else { $areaH = 405 } }
    if (-not $ws) {
      $addr = $null
      if ($i -lt $cells.Count) {
        $c = $cells[$i]
        $k = $c.LastIndexOf('!')
        if ($k -gt 0) {
          $sn = $c.Substring(0, $k).Trim("'"); $addr = $c.Substring($k + 1)
          try { $ws = $wb.Worksheets.Item($sn) } catch { throw ('USER|' + (T 'noSheet' $sn)) }
        } else { $addr = $c; $ws = $startSheet }
      } elseif ($prev) {
        # below the page before it, two rows apart
        $ws = $wb.Worksheets.Item($prev.Sheet)
        $ps = $ws.Shapes.Item("htmlArea$($prev.N)")
        $addr = $ws.Cells.Item([int]$ps.BottomRightCell.Row + 2, [int]$ps.TopLeftCell.Column).Address($false, $false)
      } else {
        if (-not $homeSheet) {
          if ($isNewBook) { $homeSheet = $wb.Worksheets.Item(1) }
          else { $homeSheet = $wb.Worksheets.Add([Type]::Missing, $startSheet) }
          $homeSheet.Name = Get-UniqueSheetName $wb (T 'sheetName')
          $homeSheet.Activate()
          try { $win.DisplayGridlines = $false } catch {}
        }
        $ws = $homeSheet; $addr = 'B2'
      }
      $anchor = $ws.Range($addr)
      $left = [double]$anchor.Left; $top = [double]$anchor.Top
    }
    $ph = $ws.Shapes.AddShape(1, $left, $top, $areaW, $areaH)
    $ph.Name = "htmlArea$n"
    $ph.Fill.ForeColor.RGB = 16777215
    $ph.Line.Visible = 0
    $meta = "cw=$pcw;ch=$pch;bg=#ffffff;kind=$($b.Kind);hash=$($b.Hash)"
    $row = Add-PageRows $ds $n $b $meta
    $p = [pscustomobject]@{ N = $n; B = $b; Sheet = [string]$ws.Name; Cell = [string]$ph.TopLeftCell.Address($false, $false); W = $areaW; H = $areaH; Row = $row; Fluid = ($pcw -eq 0); State = ''; Slow = $false; Png = ''; Keys = 0; NoPic = $false }
    [void]$new.Add($p)
    $prev = $p
  }
  $count = 0; $last = Get-LastRow $ds
  for ($r = 3; $r -le $last; $r++) { if ([string]$ds.Cells.Item($r, 1).Value2 -eq 'page') { $count++ } }
  $ds.Cells.Item(1, 3).Value2 = [string]$count
  $ds.Visible = 2
  $wb.Worksheets.Item($new[0].Sheet).Activate()
  $stage1 = Join-Path $work 'stage1.xlsm'
  $stage2 = Join-Path $work 'xlhtml-build.xlsm'
  $wb.SaveAs($stage1, 52)
  $wb.Close($false)
  Add-VbaToXlPackage $stage1 $vba $stage2

  # ---- 4. run the pages, take their pictures
  Say (T 'step4')
  $app.AutomationSecurity = 1
  $app.EnableEvents = $true
  $wb = $app.Workbooks.Open($stage2, 0, $false)
  $ver = Invoke-XlMacro $app $wb 'XlHtml_Version'
  if ($ver -notmatch '^\d+\.\d+\.\d+$') { throw ('USER|' + (T 'macroFail' (($ver + ' ' + ((Get-XlDialogs) -join ' / ')).Trim()))) }
  try { $app.WindowState = -4137 } catch {}
  $win = $wb.Windows.Item(1)
  $ds = $wb.Worksheets.Item($DataSheet)
  [void](Invoke-XlMacro $app $wb 'XlHtml_Start')
  $engine = $true
  foreach ($p in $new) {
    $ws = $wb.Worksheets.Item($p.Sheet)
    $ws.Activate()
    $zoom0 = 100; try { $zoom0 = [int]$win.Zoom; $win.Zoom = 100 } catch {}
    $sr = [int]$win.ScrollRow; $sc = [int]$win.ScrollColumn
    [void](Show-Page $app $wb $p)
    $p.State = Wait-PageState $app $wb $p.N 30
    $p.Png = Join-Path $work "page$($p.N).png"
    $shot = 'FAIL'
    if ($p.State -eq 'LIVE' -or $p.State -eq 'shown-loading' -or $p.State -eq 'loaded') {
      if ($p.State -ne 'LIVE') { $p.Slow = $true }
      Start-Sleep -Milliseconds $SettleMs
      $bg = Invoke-XlMacro $app $wb 'XlHtml_Eval' @($p.N, $BgJs)
      if ($bg -match '#([0-9a-fA-F]{6})') {
        $cellMeta = $ds.Cells.Item($p.Row, 4)
        $cellMeta.Value2 = ([string]$cellMeta.Value2) -replace 'bg=#[0-9a-fA-F]{6}', ('bg=#' + $Matches[1].ToLowerInvariant())
      }
      $shot = Invoke-XlMacro $app $wb 'XlHtml_Snap' @($p.N, $p.Png)
      # the cells the page uses: with this list a browser (Excel for Mac) gets the values the cells have
      if ($p.B.Kind -ne 'url') {
        $used = Invoke-XlMacro $app $wb 'XlHtml_Eval' @($p.N, '(window.xl&&window.xl.__used)?window.xl.__used():[]')
        $keys = New-Object Collections.ArrayList
        try { $parsed = $used | ConvertFrom-Json; foreach ($k in $parsed) { if ($k -is [string] -and $k.Length -ge 3 -and $k.Length -le 500) { [void]$keys.Add($k) } } } catch {}
        $p.Keys = $keys.Count
        if ($keys.Count -gt 0) {
          $r = (Get-LastRow $ds) + 1; $c = 3
          $ds.Cells.Item($r, 1).Value2 = 'snap'; $ds.Cells.Item($r, 2).Value2 = [string]$p.N
          foreach ($k in $keys) {
            if ($c -gt 1900) { $r++; $c = 3; $ds.Cells.Item($r, 1).Value2 = 'snap'; $ds.Cells.Item($r, 2).Value2 = [string]$p.N }
            $ds.Cells.Item($r, $c).Value2 = [string]$k; $c++
          }
        }
      }
    } elseif ($p.State -eq 'no-engine') { $engine = $false }
    if ($shot -ne 'OK' -or -not (Test-Path -LiteralPath $p.Png)) {
      New-XlPlaceholderPng $p.Png ([int]($p.W * 2)) ([int]($p.H * 2)) $p.B.Title
      $p.NoPic = $true
    }
    try { $win.ScrollRow = $sr; $win.ScrollColumn = $sc; $win.Zoom = $zoom0 } catch {}
  }
  $status1 = Invoke-XlMacro $app $wb 'XlHtml_Status'
  [void](Invoke-XlMacro $app $wb 'XlHtml_Stop')

  # the place holders become the pictures (with the hint) that every Excel shows
  $hintText = $Hint; if (-not $hintText) { $hintText = T 'hint' }
  foreach ($p in $new) {
    $ws = $wb.Worksheets.Item($p.Sheet)
    $ph = $ws.Shapes.Item("htmlArea$($p.N)")
    $l = [double]$ph.Left; $t = [double]$ph.Top; $w = [double]$ph.Width; $h = [double]$ph.Height
    $ph.Delete()
    # a rectangle filled with the picture (not a picture object): the code in the workbook can give it a new
    # picture when the page has changed (saving, printing)
    $pic = $ws.Shapes.AddShape(1, $l, $t, $w, $h)
    $pic.Line.Visible = 0
    try { $pic.Shadow.Visible = 0 } catch {}
    $pic.Fill.UserPicture($p.Png)
    $area = $pic
    if (-not $NoHint -and $w -ge 260 -and $h -ge 60) {
      $pic.Name = "htmlPic$($p.N)"
      $lbl = $ws.Shapes.AddShape(5, $l, $t, 60, 18)
      $lbl.Name = "htmlHint$($p.N)"
      try { $lbl.Adjustments.Item(1) = 0.5 } catch {}
      $lbl.Fill.ForeColor.RGB = 2562065
      $lbl.Fill.Transparency = 0.18
      $lbl.Line.Visible = 0
      $tf = $lbl.TextFrame2
      $tf.WordWrap = 0
      $tf.AutoSize = 1
      $tf.MarginLeft = 9; $tf.MarginRight = 9; $tf.MarginTop = 3; $tf.MarginBottom = 3
      $tf.VerticalAnchor = 3
      $tf.TextRange.Text = $hintText
      $tf.TextRange.Font.Size = 9
      $tf.TextRange.Font.Fill.ForeColor.RGB = 16777215
      if ([double]$lbl.Width -gt ($w - 16)) { $tf.AutoSize = 0; $tf.WordWrap = -1; $lbl.Width = $w - 16; $tf.AutoSize = 1 }
      $lbl.Left = $l + $w - [double]$lbl.Width - 8
      $lbl.Top = $t + $h - [double]$lbl.Height - 8
      $area = $ws.Shapes.Range(@([string]$pic.Name, [string]$lbl.Name)).Group()
    }
    $area.Name = "htmlArea$($p.N)"
    $area.OnAction = 'XlHtml_Click'
    $area.Placement = 2
    if ($p.Fluid) { $area.LockAspectRatio = 0 } else { $area.LockAspectRatio = -1 }
    try { $area.AlternativeText = 'HTML: ' + $p.B.Title } catch {}
  }
  $first = $new[0]
  $ws = $wb.Worksheets.Item($first.Sheet)
  $ws.Activate()
  if ($homeSheet -or $isNewBook) { try { [void]$ws.Range('A1').Select(); $win.ScrollRow = 1; $win.ScrollColumn = 1 } catch {} }
  $wb.Save()

  # ---- 5. the finished workbook once more: does page 1 run where its picture is?
  Say (T 'step5')
  [void](Invoke-XlMacro $app $wb 'XlHtml_Start')
  [void](Show-Page $app $wb $first)
  $live = Wait-PageState $app $wb $first.N 30
  if ($live -eq 'failed') {
    # On a PC whose graphics card is busy, the engine that drew the pictures may still be ending, and the new
    # one does not come up in time (see Clear-XlEngine). The file is all right; only this check came too
    # early. Once more, after the old engine has had time to go.
    [void](Invoke-XlMacro $app $wb 'XlHtml_Stop')
    [void](Clear-XlEngine 45)
    [void](Invoke-XlMacro $app $wb 'XlHtml_Start')
    [void](Show-Page $app $wb $first)
    $live = Wait-PageState $app $wb $first.N 45
  }
  Start-Sleep -Milliseconds 700
  $rect = Invoke-XlMacro $app $wb 'XlHtml_Rect' @($first.N)
  $areaRect = Invoke-XlMacro $app $wb 'XlHtml_AreaRect' @($first.N)
  $shotFile = Join-Path $work 'preview.png'
  try { [void][DeskKit.Desk]::Capture($script:XlDesk, [IntPtr][int64]$win.Hwnd, $shotFile, 2) } catch {}
  $self = Invoke-XlMacro $app $wb 'XlHtml_SelfTest'
  $status2 = Invoke-XlMacro $app $wb 'XlHtml_Status'
  [IO.File]::WriteAllText((Join-Path $work 'status.txt'), ($status1 + "`r`n=====`r`n" + $status2 + "`r`nrect=" + $rect + "`r`narea=" + $areaRect + "`r`ndialogs=" + ((Get-XlDialogs) -join ' / ')), $script:Utf8NoBom)
  [void](Invoke-XlMacro $app $wb 'XlHtml_Stop')
  $wb.Saved = $true
  $wb.Close($false)
  Stop-XlWatch
  [void](Stop-Xl)

  # ---- result
  $final = Copy-Deliver $stage2 $outPath
  if (-not $final) { throw ('USER|' + (T 'deliverFail' $outPath $stage2)) }
  Say ''
  Say (T 'done' $final (Format-Size (Get-Item -LiteralPath $final).Length))
  if ($script:XlBackup) { Say (T 'backup' $script:XlBackup) }
  foreach ($p in $new) { Say (T 'pageLine' $p.N $p.B.Title $p.Sheet $p.Cell ([Math]::Round($p.W)) ([Math]::Round($p.H))) }
  if (-not $engine -or $live -eq 'no-engine') { Say (T 'noEngine') }
  elseif ($live -ne 'LIVE') { Say (T 'liveOff' $live (Join-Path $work 'status.txt')); $code = 3 }
  else {
    $same = $false
    if ($rect -match '^(-?\d+),(-?\d+),(\d+),(\d+)\|' ) {
      $bx = [int]$Matches[1]; $by = [int]$Matches[2]; $bw = [int]$Matches[3]; $bh = [int]$Matches[4]
      if ($areaRect -match '^(-?\d+),(-?\d+),(\d+),(\d+)$') {
        $same = ([Math]::Abs($bx - [int]$Matches[1]) -le 1 -and [Math]::Abs($by - [int]$Matches[2]) -le 1 -and $bw -le ([int]$Matches[3] + 1) -and $bh -le ([int]$Matches[4] + 1))
      }
    }
    if ($same) { Say (T 'liveOk') } else { Say (T 'liveShift' ($rect -split '\|')[0] $areaRect); $code = 3 }
  }
  # The engine is there, and yet a page has the stand-in for its picture: the page did not come up in time,
  # or its picture could not be taken. The check above can still pass (it looks at the page, not at the
  # picture), and the build said nothing while Excel without macros shows the stand-in.
  if ($engine) { foreach ($p in $new) { if ($p.NoPic) { Say (T 'picOff' $p.N $p.State); $code = 3 } } }
  if ($self.StartsWith('OK')) { Say (T 'macOk' $self.Substring(3)) }
  elseif ($self.StartsWith('SKIP')) { Say (T 'macSkip' $self.Substring(5)) }
  elseif ($self -notmatch 'no pages') { Say (T 'macFail' $self); $code = 3 }
  foreach ($line in ($status2 -split "`n")) { if ($line -match '^page (\d+):.*err=\[(.+)\]\s*$') { Say (T 'pageErr' $Matches[1] $Matches[2].Trim(' |')) } }
  Say (T 'notes')
  foreach ($p in $new) {
    $b = $p.B
    if ($p.Slow) { Say (T 'noteSlow' $p.N) }
    if ($b.Remote.Count -gt 0) { Say (T 'noteRemote' $p.N $b.Remote.Count $b.Remote[0]) }
    if ($b.Missing.Count -gt 0) { Say (T 'noteMissing' $p.N $b.Missing.Count $b.Missing[0]) }
    if ($b.Outside.Count -gt 0) { Say (T 'noteOutside' $p.N $b.Outside.Count $b.Outside[0]) }
    if ($b.NonAscii.Count -gt 0) { Say (T 'noteNonAscii' $p.N $b.NonAscii.Count $b.NonAscii[0]) }
    # The files of a page are written below the folder of the person who opens the workbook (about 80
    # characters); the page engine does not read a file whose whole path has 260 characters or more.
    $long = @($b.Files | Where-Object { $_.Rel.Length -gt 170 } | Sort-Object { - $_.Rel.Length })
    if ($long.Count -gt 0) { Say (T 'noteLong' $p.N $long.Count $long[0].Rel.Length) }
    if ($b.NeedsServer) { Say (T 'noteServer' $p.N) }
    if ($b.Cells -or $p.Keys -gt 0) { Say (T 'noteCells' $p.N $p.Keys) }
  }
  Say (T 'noteMac')
  if (Test-Path -LiteralPath $shotFile) {
    if ($Preview) { try { $pv = Resolve-UserPath $Preview $cwd; [IO.File]::Copy($shotFile, $pv, $true); $shotFile = $pv } catch {} }
    Say (T 'preview' $shotFile)
  }
  if ($Open) { try { Start-Process -FilePath $final } catch {} }
} catch {
  Say ''
  Say ((T 'failed') + ' ' + (Convert-XlError $_))
  $d = Get-XlDialogs
  if ($d.Count -gt 0) { Say ('Excel: ' + ($d -join ' / ')) }
  $code = 1
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
exit $code
