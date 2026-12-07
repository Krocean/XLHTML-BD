# Dot-source. What the scripts of XLHTML-BD share: the separate, hidden Excel that does the work, the macro
# project, the package (zip) changes, small helpers.
#
# The hidden Excel runs on its own Windows desktop, so nothing appears on screen and an Excel window the user
# has open is never touched. (The technique and the two C# files are those of PPHTML-BD, MIT License.)
#
# All script files are plain ASCII on purpose: Windows PowerShell 5.1 reads a script file without a byte order
# mark in the PC's legacy code page. Texts for people are in assets\strings.*.json (UTF-8).
$script:XlDesk = 'XlHtmlDesk'
$script:XlLib = $PSScriptRoot
$script:XlScripts = Split-Path -Parent $script:XlLib
$script:XlHome = Split-Path -Parent $script:XlScripts
$script:Utf8NoBom = New-Object Text.UTF8Encoding($false)
$script:XlWatch = $null
$script:XlLock = $null
Add-Type -AssemblyName System.Drawing, System.IO.Compression, System.IO.Compression.FileSystem
if (-not ('DeskKit.Desk' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $script:XlScripts 'cs\DeskKit.cs'))) -ReferencedAssemblies System.Drawing }

function Initialize-Console { try { [Console]::OutputEncoding = $script:Utf8NoBom } catch {} }
function Say([string]$Text) { [Console]::Out.WriteLine($Text) }

# ---- texts ------------------------------------------------------------------------------------------------
function Initialize-XlText([string]$Lang) {
  if (-not $Lang) {
    # Korean when Windows shows Korean or the region of the PC is Korea (the display language alone is often English)
    $Lang = 'en'
    foreach ($c in [Globalization.CultureInfo]::CurrentUICulture, [Globalization.CultureInfo]::CurrentCulture, [Globalization.CultureInfo]::InstalledUICulture) {
      if ($c.TwoLetterISOLanguageName -eq 'ko') { $Lang = 'ko' }
    }
    try { if ([Text.Encoding]::Default.CodePage -eq 949) { $Lang = 'ko' } } catch {}
  }
  $file = Join-Path $script:XlHome ("assets\strings.$Lang.json")
  if (-not (Test-Path -LiteralPath $file)) { $file = Join-Path $script:XlHome 'assets\strings.en.json' }
  $script:XlText = [IO.File]::ReadAllText($file, [Text.Encoding]::UTF8) | ConvertFrom-Json
}
function T([string]$Key) {
  $s = $script:XlText.$Key
  if (-not $s) { return $Key }
  if ($args.Count -gt 0) { return ($s -f $args) }
  return $s
}

# ---- folders and files ------------------------------------------------------------------------------------
function Get-XlRoot {
  $r = Join-Path $env:LOCALAPPDATA 'xl-html'
  if (-not (Test-Path -LiteralPath $r)) { New-Item -ItemType Directory -Force $r | Out-Null }
  return (Get-Item -LiteralPath $r).FullName
}
function Remove-XlOld([string]$Dir, [int]$Days) {
  Get-ChildItem -LiteralPath $Dir -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$Days) } | ForEach-Object {
    try { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop } catch {}
  }
}
function New-XlWorkDir([string]$Kind) {
  $root = Join-Path (Get-XlRoot) 'work'
  if (-not (Test-Path -LiteralPath $root)) { New-Item -ItemType Directory -Force $root | Out-Null }
  Remove-XlOld $root 3
  $d = Join-Path $root ("{0}-{1}-{2}" -f $Kind, (Get-Date -Format 'yyyyMMdd-HHmmss'), ([Guid]::NewGuid().ToString('N').Substring(0, 4)))
  New-Item -ItemType Directory -Force $d | Out-Null
  return $d
}
function Invoke-Retry([scriptblock]$Action, [int]$Times = 5, [int]$DelayMs = 500) {
  for ($i = 1; $i -le $Times; $i++) {
    try { return (& $Action) } catch { if ($i -eq $Times) { throw }; Start-Sleep -Milliseconds $DelayMs }
  }
}
function Resolve-UserPath([string]$Path, [string]$BaseDir) {
  if (-not $Path) { return $null }
  $p = $Path.Trim().Trim('"')
  # the long form of a path (\\?\C:\...), as some programs hand it on: the plain form means the same, and the
  # commands of PowerShell work with the plain form only (in the long form, files next to the page were not found)
  if ($p.StartsWith('\\?\UNC\')) { $p = '\\' + $p.Substring(8) } elseif ($p.StartsWith('\\?\')) { $p = $p.Substring(4) }
  if ([IO.Path]::IsPathRooted($p)) { return [IO.Path]::GetFullPath($p) }
  return [IO.Path]::GetFullPath((Join-Path $BaseDir $p))
}
# Reads a file the user points at. Security software on some PCs refuses script hosts access to files in
# Desktop / Documents: the caller turns "ACCESS-DENIED|path" into a plain explanation.
function Read-XlBytes([string]$Path) {
  try { return (Invoke-Retry { [IO.File]::ReadAllBytes($Path) } 3 300) }
  catch { throw ('ACCESS-DENIED|' + $Path) }
}
# Copies a finished file to where the user wants it. A file that is already there is kept as a backup first.
# If the name is in use (the file is open in Excel), a numbered name is tried. Returns the path, or $null.
function Copy-Deliver([string]$Source, [string]$Dest) {
  $dir = Split-Path -Parent $Dest
  try { if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null } } catch {}
  $name = [IO.Path]::GetFileNameWithoutExtension($Dest)
  $ext = [IO.Path]::GetExtension($Dest)
  $script:XlBackup = $null
  for ($i = 1; $i -le 4; $i++) {
    $target = if ($i -eq 1) { $Dest } else { Join-Path $dir ("{0} ({1}){2}" -f $name, $i, $ext) }
    try {
      if (Test-Path -LiteralPath $target) {
        $bdir = Join-Path (Get-XlRoot) 'backup'
        if (-not (Test-Path -LiteralPath $bdir)) { New-Item -ItemType Directory -Force $bdir | Out-Null }
        Remove-XlOld $bdir 14
        $b = Join-Path $bdir ("{0}-{1}{2}" -f $name, (Get-Date -Format 'yyyyMMdd-HHmmss'), $ext)
        [IO.File]::Copy($target, $b, $true)
        $script:XlBackup = $b
      }
      [IO.File]::Copy($Source, $target, $true)
      return $target
    } catch {}
  }
  return $null
}

# ---- the hidden Excel -------------------------------------------------------------------------------------
function Find-ExcelExe {
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe') {
    try {
      $p = (Get-ItemProperty -LiteralPath $k -ErrorAction Stop).'(default)'
      if ($p) { $p = $p.Trim('"'); if (Test-Path -LiteralPath $p) { return $p } }
    } catch {}
  }
  return $null
}
function Get-XlMains {
  if (-not [DeskKit.Desk]::Exists($script:XlDesk)) { return @() }
  # The hidden desktop goes away with the last program on it. Between the look above and this one it can be
  # gone: the Excel of a build that just finished is ending (seen: a build started right after new-book.ps1
  # stopped with "OpenDesktop failed 2"). No desktop means no Excel on it.
  try { return @([DeskKit.Desk]::Windows($script:XlDesk, 0) | Where-Object { $_.Class -eq 'XLMAIN' }) } catch { return @() }
}
function Get-XlPids { return @(Get-XlMains | ForEach-Object { $_.Pid } | Select-Object -Unique) }
# Application object of the hidden Excel (through its sheet window, so it can never be another Excel).
function Get-XlApp {
  foreach ($w in (Get-XlMains)) {
    $x7 = [DeskKit.Desk]::FindDescendant($script:XlDesk, $w.Hwnd, 'EXCEL7', 0)
    if ($x7 -ne [IntPtr]::Zero) { try { return ([DeskKit.Desk]::NativeOm($script:XlDesk, $x7)).Application } catch {} }
  }
  throw 'the hidden Excel is not reachable'
}
function Add-ZipText($Zip, [string]$Name, [string]$Text) {
  $e = $Zip.CreateEntry($Name, [IO.Compression.CompressionLevel]::Optimal)
  $s = $e.Open(); $b = $script:Utf8NoBom.GetBytes($Text); $s.Write($b, 0, $b.Length); $s.Dispose()
}
# The smallest workbook there is. The hidden Excel is started with it: an open workbook gives the instance a
# sheet window, and that window is how the instance is reached.
function New-XlAnchor([string]$Path) {
  $fs = [IO.File]::Create($Path)
  $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
  try {
    Add-ZipText $zip '[Content_Types].xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
    Add-ZipText $zip '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    Add-ZipText $zip 'xl/workbook.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="xl-html" sheetId="1" r:id="rId1"/></sheets></workbook>'
    Add-ZipText $zip 'xl/_rels/workbook.xml.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    Add-ZipText $zip 'xl/worksheets/sheet1.xml' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'
  } finally { $zip.Dispose(); $fs.Dispose() }
}
# The hidden Excel is one for the PC, and one build at a time has it. A build that started while another was
# running used to end the Excel of that other build, which then failed ("RPC_E_DISCONNECTED", a call on
# nothing): two lots of files dropped on html2xl.cmd one after the other, or two agents on one PC. The build
# that has the hidden Excel keeps a file open that no second process can open. Windows lets the file go when
# that process ends, however it ends, so a build that died never keeps the next one out.
# Waits up to $WaitSec for a build that has it. $false: another build still has it.
function Enter-XlLock([int]$WaitSec = 0) {
  if ($script:XlLock) { return $true }
  $dir = Join-Path (Get-XlRoot) 'hd'
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $told = $false
  while ($true) {
    try {
      if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
      $script:XlLock = [IO.File]::Open((Join-Path $dir 'in-use.lock'), [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
      return $true
    } catch {
      $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
      # 32 = the file is open in another process. Anything else (the folder cannot be written): no waiting,
      # the build goes on as it did before there was this file.
      if (($e.HResult -band 0xFFFF) -ne 32) { return $true }
    }
    if ($sw.Elapsed.TotalSeconds -ge $WaitSec) { return $false }
    if (-not $told) { $told = $true; Say (T 'xlWait' $WaitSec) }
    Start-Sleep -Milliseconds 300
  }
}
function Exit-XlLock {
  if ($script:XlLock) { try { $script:XlLock.Dispose() } catch {} }
  $script:XlLock = $null
}
# Ends what is left on the hidden desktop, unless another build is using it right now. -KeepLock: this build
# goes on with a new Excel.
function Stop-Xl([switch]$KeepLock) {
  if (-not (Enter-XlLock)) { return 'in use' }
  try { return (Stop-XlNow) } finally { if (-not $KeepLock) { Exit-XlLock } }
}
# Ends what is left on the hidden desktop. Only ever touches processes that own Excel windows there.
function Stop-XlNow {
  $pids = Get-XlPids
  if ($pids.Count -eq 0) { return 'not running' }
  # Excel does not end while the script still holds one of its objects - a workbook, a sheet, a window - in a
  # variable: it sat out the eight seconds below and was ended by force, at the end of every build. The only
  # COM objects these scripts ever hold are those of the hidden Excel, and that Excel is going: all of them
  # are let go first, wherever a variable (or a table in a variable) holds one.
  foreach ($v in @(Get-Variable -ErrorAction SilentlyContinue)) {
    $o = $v.Value
    $held = @()
    if ($o -is [__ComObject]) { $held = , $o }
    elseif ($o -is [Collections.IDictionary]) { $held = @($o.Values | Where-Object { $_ -is [__ComObject] }) }
    foreach ($h in $held) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($h) } catch {} }
  }
  $o = $null; $held = $null; $h = $null; $v = $null
  try {
    $app = Get-XlApp
    $app.DisplayAlerts = $false
    for ($i = $app.Workbooks.Count; $i -ge 1; $i--) {
      try { $w = $app.Workbooks.Item($i); $w.Saved = $true; $w.Close($false); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($w) } catch {}
    }
    $w = $null
    $app.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
  } catch {}
  $app = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt 8 -and @($pids | Where-Object { Get-Process -Id $_ -ErrorAction SilentlyContinue }).Count -gt 0) { Start-Sleep -Milliseconds 300 }
  $forced = $false
  foreach ($p in $pids) { if (Get-Process -Id $p -ErrorAction SilentlyContinue) { try { Stop-Process -Id $p -Force -ErrorAction Stop; $forced = $true } catch {} } }
  if ($forced) { return 'ended (forced)' }
  return 'ended'
}
# The page engine (WebView2) of the hidden Excel runs in processes of its own. They end a moment after the
# engine is closed - or half a minute after, when another program keeps the graphics card of the PC busy. An
# engine that is started while the old one is still ending waits for it and does not come up in time. (Seen
# while another program used 90 % of the GPU: the old engine took more than 20 seconds to end, and builds
# reported "the page did not come up on the sheet".) This waits up to $WaitSec for those processes to end.
# With -EndRest it then ends what is left: only when no hidden Excel is running, because an Excel whose old
# engine is ended from outside cannot start a new one (it answers 800700AA, "in use"). It counts only
# processes that were started for the profile of the hidden Excel: never the engine of an Excel the user has
# open, which has a profile of its own.
function Clear-XlEngine([int]$WaitSec = 6, [switch]$EndRest) {
  $dir = Join-Path (Join-Path (Get-XlRoot) 'hd') 'wvdata'
  $like = '*' + [Management.Automation.WildcardPattern]::Escape($dir) + '*'
  $find = { @(Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -like $like }) }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $left = @()
  while ($true) {
    $left = & $find
    if ($left.Count -eq 0) { return 'gone' }
    if ($sw.Elapsed.TotalSeconds -ge $WaitSec) { break }
    Start-Sleep -Milliseconds 250
  }
  if (-not $EndRest) { return 'still there' }
  foreach ($p in $left) { try { Stop-Process -Id $p.ProcessId -Force -ErrorAction Stop } catch {} }
  $sw.Restart()
  while ($sw.Elapsed.TotalSeconds -lt 3 -and (& $find).Count -gt 0) { Start-Sleep -Milliseconds 200 }
  return 'ended'
}
# Asks a window of the hidden Excel that waits for an answer to close (the same as its X or Esc).
function Close-XlPrompt($Win) { [void][DeskKit.Desk]::Close($script:XlDesk, $Win.Hwnd) }
# One try at starting the hidden Excel. Returns its Application object, or as a text why it did not come up:
# 'ended' (the process is gone), 'blocked' (a window of Excel waits for an answer and does not close) or
# 'timeout'. An Excel that did not come up is ended before this returns.
function Start-XlOnce([string]$Exe, [string]$Anchor, [string]$Dir, [int]$WaitSec, [int]$BlockedSec = 8) {
  # /x = a process of its own, also when an Excel is already running
  $newPid = [DeskKit.Desk]::Start($script:XlDesk, ('"{0}" /x "{1}"' -f $Exe, $Anchor), $Dir)
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $asked = $null
  $why = 'timeout'
  while ($sw.Elapsed.TotalSeconds -lt $WaitSec) {
    Start-Sleep -Milliseconds 500
    try {
      $app = Get-XlApp
      if ($app.Workbooks.Count -ge 1) { return $app }
    } catch {}
    if (-not (Get-Process -Id $newPid -ErrorAction SilentlyContinue)) { return 'ended' }
    $open = @()
    try { $open = @([DeskKit.Desk]::Windows($script:XlDesk, $newPid) | Where-Object { $_.Visible -and ($_.Class -eq '#32770' -or $_.Class -eq 'NUIDialog') }) } catch {}
    if ($open.Count -eq 0) { $asked = $null; continue }
    foreach ($w in $open) { Close-XlPrompt $w }
    if (-not $asked) { $asked = [Diagnostics.Stopwatch]::StartNew() }
    elseif ($asked.Elapsed.TotalSeconds -ge $BlockedSec) { $why = 'blocked'; break }
  }
  try { Stop-Process -Id $newPid -Force -ErrorAction SilentlyContinue } catch {}
  $sw.Restart()
  while ($sw.Elapsed.TotalSeconds -lt 5 -and (Get-Process -Id $newPid -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 200 }
  return $why
}
# Starts the hidden Excel and returns its Application object.
function Start-Xl([int]$WaitSec = 90) {
  # a build that is running is waited for; what a build that is gone left behind is ended
  if (-not (Enter-XlLock 120)) { throw 'XL-BUSY' }
  [void](Stop-Xl -KeepLock)
  # what the engine of the Excel before this one left behind
  [void](Clear-XlEngine 6 -EndRest)
  $exe = Find-ExcelExe
  if (-not $exe) { throw 'NO-EXCEL' }
  $dir = Join-Path (Get-XlRoot) 'hd'
  if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
  # The page engine (WebView2) of the hidden Excel gets a browser profile of its own: it must never share one
  # with an Excel the user has open (the code in the workbook reads this variable).
  $env:XLHTML_WV2_DATA = Join-Path $dir 'wvdata'
  $anchor = Join-Path $dir 'anchor.xlsx'
  if (-not (Test-Path -LiteralPath $anchor)) { New-XlAnchor $anchor }
  # Excel itself now and then fails while it starts. Seen on the PC this was written on: Excel ended with an
  # error of its own (0xc0000005 in oleaut32.dll) a second after it was started, and the start after that asked
  # "start in safe mode?" - a question that does not close when asked to - until the 90 seconds were over. Two
  # builds in a row failed. Both are over with one more start, so a start that ends at once, or that waits for
  # an answer, is tried again. A start that only takes long is not: a second wait would not be shorter.
  $why = ''
  for ($try = 1; $try -le 3; $try++) {
    $r = Start-XlOnce $exe $anchor $dir $WaitSec
    if ($r -isnot [string]) { return $r }
    $why = $r
    if ($why -eq 'timeout') { break }
    [void](Stop-Xl -KeepLock)
    Start-Sleep -Milliseconds 700
  }
  if ($why -eq 'ended') { throw 'XL-ENDED' }
  if ($why -eq 'blocked') { throw 'XL-BLOCKED' }
  throw 'XL-TIMEOUT'
}
# While the build runs, message boxes of the hidden Excel (a macro error, a question) are written down and
# closed, so that the build never waits for a click nobody can make.
function Start-XlWatch {
  $state = [hashtable]::Synchronized(@{ stop = $false; dialogs = (New-Object Collections.ArrayList) })
  $ps = [PowerShell]::Create()
  [void]$ps.AddScript({
    param($desk, $state)
    while (-not $state.stop) {
      Start-Sleep -Milliseconds 300
      try {
        foreach ($w in [DeskKit.Desk]::Windows($desk, 0)) {
          if ($w.Visible -and ($w.Class -eq '#32770' -or $w.Class -eq 'NUIDialog')) {
            [void]$state.dialogs.Add(('[' + $w.Title + '] ' + $w.ChildText))
            [void][DeskKit.Desk]::Close($desk, $w.Hwnd)
          }
        }
      } catch {}
    }
  }).AddArgument($script:XlDesk).AddArgument($state)
  $script:XlWatch = @{ ps = $ps; state = $state; handle = $ps.BeginInvoke() }
}
function Get-XlDialogs { if ($script:XlWatch) { return @($script:XlWatch.state.dialogs.ToArray()) }; return @() }
function Stop-XlWatch {
  if (-not $script:XlWatch) { return }
  $script:XlWatch.state.stop = $true
  try { [void]$script:XlWatch.ps.EndInvoke($script:XlWatch.handle) } catch {}
  try { $script:XlWatch.ps.Dispose() } catch {}
}
# Runs a macro of a workbook open in the hidden Excel (works without access to the VBA project).
function Invoke-XlMacro($App, $Wb, [string]$Name, [object[]]$MacroArgs = @()) {
  $full = "'" + ([string]$Wb.Name).Replace("'", "''") + "'!" + $Name
  $callArgs = New-Object Collections.Generic.List[object]
  $callArgs.Add($full)
  foreach ($a in $MacroArgs) { $callArgs.Add($a) }
  try { return [string]($App.GetType().InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $App, $callArgs.ToArray())) }
  catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; return "RUN $Name FAILED: $($e.Message)" }
}

# ---- the macro project ------------------------------------------------------------------------------------
# Writes the VBA project of XLHTML-BD (the text sources in scripts\vba) to a file. The project holds source
# only; Excel compiles it when the workbook is opened. (Access to the VBA object model is normally blocked,
# and nothing in this project changes a security setting, so the file format is written directly.)
# $Docs: the modules of the workbook and its sheets ("ThisWorkbook|wb", "Sheet1|ws", ...; Set-XlCodeNames).
function New-XlVbaProject([string]$OutFile, [string]$SrcDir = '', [int]$CodePage = 0, [string[]]$Docs = @()) {
  if (-not ('OleKit.VbaProj' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $script:XlScripts 'cs\VbaKit.cs'))) }
  $src = $SrcDir
  if (-not $src) { $src = Join-Path $script:XlScripts 'vba' }
  $mods = @('modXlHtml.bas', 'modXlWv2.bas', 'clsXlEvents.cls')
  foreach ($m in $mods) {
    $t = [IO.File]::ReadAllText((Join-Path $src $m))
    foreach ($ch in $t.ToCharArray()) { if ([int]$ch -gt 127) { throw "VBA source $m contains a non-ASCII character" } }
    foreach ($line in ($t -split "`n")) { if ($line.TrimEnd("`r").Length -gt 1000) { throw "VBA source $m has a line longer than 1000 characters" } }
  }
  $pf = $env:ProgramFiles
  $refs = @(
    ('VBA|*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#' + $pf + '\Common Files\Microsoft Shared\VBA\VBA7.1\VBE7.DLL#Visual Basic For Applications'),
    ('Excel|*\G{00020813-0000-0000-C000-000000000046}#1.9#0#' + $pf + '\Microsoft Office\root\Office16\EXCEL.EXE#Microsoft Excel 16.0 Object Library'),
    'stdole|*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation',
    ('Office|*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#' + $pf + '\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library')
  )
  # code page of the project = the one this Windows uses for programs without Unicode (Excel names its own
  # modules in it); the sources themselves are ASCII and read the same in every code page
  $cp = 1252; $lcid = 0x0409
  try { $cp = [Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage; if ($cp -lt 874 -or $cp -gt 1258) { $cp = 1252 } } catch {}
  if ($CodePage -gt 0) { $cp = $CodePage }
  if ($cp -eq 949) { $lcid = 0x0412 } elseif ($cp -eq 932) { $lcid = 0x0411 } elseif ($cp -eq 936) { $lcid = 0x0804 } elseif ($cp -eq 950) { $lcid = 0x0404 }
  return [OleKit.VbaProj]::Build($OutFile, $src, [string[]]$mods, 'VBAProject', [string[]]$refs, $cp, [uint32]$lcid, [uint32]3, 0, 0, '', [string[]]$Docs)
}

# Gives the workbook and every sheet of a workbook package a code name in plain letters (workbookPr / sheetPr
# codeName) and returns them as the list New-XlVbaProject takes. The macro project then carries a module for
# each of them under that name. Without this Excel makes the modules itself and names them in its own
# language - a Korean Excel names the one of the workbook in Korean letters - and Excel for Mac, which reads
# the names in another code page, stops at such a workbook with "Compile error: Syntax error".
# (The workbooks this is used on carry no macros of their own, so nothing refers to the old names.)
function Set-XlCodeNames([string]$Package) {
  $docs = New-Object Collections.Generic.List[string]
  $plain = '^[A-Za-z][A-Za-z0-9_]{0,30}$'
  $fs = [IO.File]::Open($Package, 'Open', 'ReadWrite')
  $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
  $readEntry = {
    param($name)
    $e = $zip.GetEntry($name); if (-not $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); $t = $sr.ReadToEnd(); $sr.Dispose(); return $t
  }
  $writeEntry = {
    param($name, [string]$text)
    $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
    $e = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
    $s = $e.Open(); $b = $script:Utf8NoBom.GetBytes($text); $s.Write($b, 0, $b.Length); $s.Dispose()
  }
  # sets the code name in the first <sheetPr> / <workbookPr> of $xml, or adds the element ($before: the
  # elements it has to stand in front of when it is new; $null = first child of the root)
  $setName = {
    param([string]$xml, [string]$tag, [string]$name, [string[]]$before)
    $m = [regex]::Match($xml, '<((?:\w+:)?)' + $tag + '\b([^>]*?)(/?)>')
    if ($m.Success) {
      $attrs = [regex]::Replace($m.Groups[2].Value, '\scodeName\s*=\s*(?:"[^"]*"|''[^'']*'')', '')
      return $xml.Substring(0, $m.Index) + '<' + $m.Groups[1].Value + $tag + ' codeName="' + $name + '"' + $attrs + $m.Groups[3].Value + '>' + $xml.Substring($m.Index + $m.Length)
    }
    $rootTag = [regex]::Match($xml, '<((?:\w+:)?)(?:workbook|worksheet|chartsheet)\b[^>]*>')
    if (-not $rootTag.Success) { return $xml }
    $pre = $rootTag.Groups[1].Value
    $at = $rootTag.Index + $rootTag.Length
    if ($before) {
      $next = [regex]::Match($xml.Substring($at), '<(?:\w+:)?(?:' + ($before -join '|') + ')\b')
      if ($next.Success) { $at += $next.Index }
    }
    return $xml.Substring(0, $at) + '<' + $pre + $tag + ' codeName="' + $name + '"/>' + $xml.Substring($at)
  }
  try {
    $bookPart = 'xl/workbook.xml'
    $top = & $readEntry '_rels/.rels'
    if ($top -and $top -match 'Type="[^"]*/officeDocument"\s+Target="/?([^"]+)"') { $bookPart = $Matches[1] }
    elseif ($top -and $top -match 'Target="/?([^"]+)"\s+Type="[^"]*/officeDocument"') { $bookPart = $Matches[1] }
    $book = & $readEntry $bookPart
    if (-not $book) { throw 'the workbook part was not found in the package' }
    $dir = ''; $k = $bookPart.LastIndexOf('/'); if ($k -ge 0) { $dir = $bookPart.Substring(0, $k + 1) }
    $rels = & $readEntry ($dir + '_rels/' + $bookPart.Substring($k + 1) + '.rels')
    $target = @{}; $kind = @{}
    foreach ($r in [regex]::Matches([string]$rels, '<Relationship\b[^>]*>')) {
      $id = ''; $t = ''; $ty = ''
      if ($r.Value -match '\bId="([^"]*)"') { $id = $Matches[1] }
      if ($r.Value -match '\bTarget="([^"]*)"') { $t = $Matches[1] }
      if ($r.Value -match '\bType="([^"]*)"') { $ty = $Matches[1] }
      if ($id) { $target[$id] = $t; $kind[$id] = $ty }
    }
    $book = & $setName $book 'workbookPr' 'ThisWorkbook' @('workbookProtection', 'bookViews', 'sheets')
    & $writeEntry $bookPart $book
    $docs.Add('ThisWorkbook|wb')
    # the sheets in the order of their tabs; names already in plain letters stay
    $sheets = New-Object Collections.ArrayList
    $used = @{ 'thisworkbook' = $true }
    foreach ($s in [regex]::Matches($book, '<(?:\w+:)?sheet\b[^>]*>')) {
      if ($s.Value -cnotmatch '\b(?:\w+:)?id="([^"]*)"') { continue }
      $id = $Matches[1]
      if (-not $target.ContainsKey($id)) { continue }
      $what = ''
      if ($kind[$id] -match '/worksheet$') { $what = 'ws' } elseif ($kind[$id] -match '/chartsheet$') { $what = 'cs' } else { continue }
      $part = $target[$id]; if ($part.StartsWith('/')) { $part = $part.TrimStart('/') } else { $part = $dir + $part }
      $xml = & $readEntry $part
      if (-not $xml) { continue }
      $name = ''
      if ($xml -match '<(?:\w+:)?sheetPr\b[^>]*?\scodeName\s*=\s*["'']([^"'']*)["'']') { $name = $Matches[1] }
      if ($name -notmatch $plain -or $used.ContainsKey($name.ToLowerInvariant())) { $name = '' }
      if ($name) { $used[$name.ToLowerInvariant()] = $true }
      [void]$sheets.Add([pscustomobject]@{ Part = $part; Xml = $xml; Name = $name; What = $what })
    }
    $n = 0
    foreach ($s in $sheets) {
      if (-not $s.Name) {
        $stem = 'Sheet'; if ($s.What -eq 'cs') { $stem = 'Chart' }
        do { $n++; $s.Name = "$stem$n" } while ($used.ContainsKey($s.Name.ToLowerInvariant()))
        $used[$s.Name.ToLowerInvariant()] = $true
      }
      $new = & $setName $s.Xml 'sheetPr' $s.Name $null
      if ($new -ne $s.Xml) { & $writeEntry $s.Part $new }
      $docs.Add($s.Name + '|' + $s.What)
    }
  } finally { $zip.Dispose(); $fs.Dispose() }
  return ,$docs.ToArray()
}

# Adds the macro project to a macro-enabled workbook package (.xlsm). Works on a copy ($Out). The project is
# made for this workbook: the sources in $SrcDir (scripts\vba when empty) and a module for the workbook and
# for every sheet (Set-XlCodeNames).
function Add-VbaToXlPackage([string]$Base, [string]$Out, [string]$SrcDir = '') {
  Invoke-Retry { [IO.File]::Copy($Base, $Out, $true) } | Out-Null
  $docs = Set-XlCodeNames $Out
  $Vba = $Out + '.vbaProject.bin'
  [void](New-XlVbaProject $Vba $SrcDir 0 $docs)
  $fs = [IO.File]::Open($Out, 'Open', 'ReadWrite')
  $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
  $readEntry = {
    param($name)
    $e = $zip.GetEntry($name); if (-not $e) { return $null }
    $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); $t = $sr.ReadToEnd(); $sr.Dispose(); return $t
  }
  $writeEntry = {
    param($name, [string]$text)
    $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
    $e = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
    $s = $e.Open(); $b = $script:Utf8NoBom.GetBytes($text); $s.Write($b, 0, $b.Length); $s.Dispose()
  }
  try {
    $ct = & $readEntry '[Content_Types].xml'
    if ($ct -notmatch 'sheet\.macroEnabled\.main\+xml') { throw 'the staged file is not a macro-enabled workbook' }
    if ($ct -notmatch 'PartName="/xl/vbaProject\.bin"') {
      $ct = $ct -replace '</Types>', '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
      & $writeEntry '[Content_Types].xml' $ct
    }
    $rels = & $readEntry 'xl/_rels/workbook.xml.rels'
    if ($rels -notmatch 'relationships/vbaProject') {
      $rels = $rels -replace '</Relationships>', '<Relationship Id="rIdXlHtmlVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'
      & $writeEntry 'xl/_rels/workbook.xml.rels' $rels
    }
    $target = 'xl/vbaProject.bin'
    if ($rels -match 'relationships/vbaProject"\s+Target="([^"]+)"') { $target = 'xl/' + $Matches[1].TrimStart('/') }
    $e = $zip.GetEntry($target); if ($e) { $e.Delete() }
    $e = $zip.CreateEntry($target, [IO.Compression.CompressionLevel]::Optimal)
    $s = $e.Open(); $b = [IO.File]::ReadAllBytes($Vba); $s.Write($b, 0, $b.Length); $s.Dispose()
  } finally { $zip.Dispose(); $fs.Dispose(); try { [IO.File]::Delete($Vba) } catch {} }
}

# "#rrggbb" -> the colour number Office uses
function ConvertTo-OleColor([string]$Hex) {
  $h = $Hex.TrimStart('#')
  return [int]([Convert]::ToInt32($h.Substring(0, 2), 16) + 256 * [Convert]::ToInt32($h.Substring(2, 2), 16) + 65536 * [Convert]::ToInt32($h.Substring(4, 2), 16))
}

# A plain picture for a page whose real picture could not be taken (no page engine on the build PC).
function New-XlPlaceholderPng([string]$Path, [int]$W, [int]$H, [string]$Title) {
  $bmp = New-Object Drawing.Bitmap($W, $H)
  $g = [Drawing.Graphics]::FromImage($bmp)
  try {
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAlias'
    $g.Clear([Drawing.Color]::FromArgb(245, 247, 250))
    $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(203, 213, 225), 2)
    $g.DrawRectangle($pen, 1, 1, $W - 3, $H - 3)
    $f1 = New-Object Drawing.Font('Segoe UI', [single]([Math]::Max(14, $H / 14)), [Drawing.FontStyle]::Bold)
    $f2 = New-Object Drawing.Font('Segoe UI', [single]([Math]::Max(9, $H / 30)))
    $fmt = New-Object Drawing.StringFormat; $fmt.Alignment = 'Center'; $fmt.LineAlignment = 'Center'
    $g.DrawString('HTML', $f1, [Drawing.Brushes]::SlateGray, (New-Object Drawing.RectangleF(0, 0, $W, [single]($H * 0.9))), $fmt)
    $g.DrawString($Title, $f2, [Drawing.Brushes]::SlateGray, (New-Object Drawing.RectangleF(0, [single]($H * 0.2), $W, [single]($H * 0.9))), $fmt)
  } finally { $g.Dispose() }
  $bmp.Save($Path, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
