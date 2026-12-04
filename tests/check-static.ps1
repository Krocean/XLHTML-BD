<#
.SYNOPSIS
  What can be checked without Excel, in a few seconds: the scripts parse, the code files are plain ASCII, the
  texts of both languages have the same keys, the documents point at files that exist, the three places
  that name the version agree, and the workbooks of the repository carry no account name and no folder of a PC.
  Runs on any Windows (also in GitHub Actions). Changes nothing.
  The pages on a sheet are checked by run-tests.ps1, which needs Excel.
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File tests\check-static.ps1
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$script:Fails = 0
$script:Count = 0
function Check([string]$Name, $Ok, [string]$Detail = '') {
  $script:Count++
  if ($Ok) { [Console]::Out.WriteLine("  ok    $Name") } else { $script:Fails++; [Console]::Out.WriteLine("  FAIL  $Name   $Detail") }
}
function Get-Files([string]$Pattern) {
  return @(Get-ChildItem -LiteralPath $root -Recurse -File -Filter $Pattern -Force | Where-Object { $_.FullName -notmatch '\\\.git\\' })
}
function Rel([string]$Full) { return $Full.Substring($root.Length).TrimStart('\') }
function Read-Text([string]$Path) { return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) }

# ---- 1. every script parses
$bad = @()
$scripts = Get-Files '*.ps1'
foreach ($f in $scripts) {
  $tokens = $null; $errors = $null
  [void][Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
  if ($errors -and $errors.Count -gt 0) { $bad += ((Rel $f.FullName) + ': ' + $errors[0].Message) }
}
Check ("PowerShell scripts parse ($($scripts.Count))") ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 2. code files are plain ASCII, VBA lines are short enough
$bad = @(); $n = 0
foreach ($pat in '*.ps1', '*.cs', '*.bas', '*.cls', '*.cmd') {
  foreach ($f in (Get-Files $pat)) {
    $n++
    $bytes = [IO.File]::ReadAllBytes($f.FullName)
    for ($i = 0; $i -lt $bytes.Length; $i++) { if ($bytes[$i] -gt 127) { $bad += ((Rel $f.FullName) + ' (byte ' + $i + ')'); break } }
  }
}
Check ("code files are plain ASCII ($n)") ($bad.Count -eq 0) ($bad -join ' | ')
$bad = @()
foreach ($pat in '*.bas', '*.cls') {
  foreach ($f in (Get-Files $pat)) {
    $no = 0
    foreach ($line in ((Read-Text $f.FullName) -split "`n")) { $no++; if ($line.TrimEnd("`r").Length -gt 1000) { $bad += ((Rel $f.FullName) + ':' + $no) } }
  }
}
Check 'VBA lines have at most 1000 characters' ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 3. JSON files read; both languages have the same texts
$bad = @(); $jsons = Get-Files '*.json'
foreach ($f in $jsons) { try { [void]((Read-Text $f.FullName) | ConvertFrom-Json) } catch { $bad += (Rel $f.FullName) } }
Check ("JSON files read ($($jsons.Count))") ($bad.Count -eq 0) ($bad -join ' | ')
$ko = @(((Read-Text (Join-Path $root 'assets\strings.ko.json')) | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $_.Name })
$en = @(((Read-Text (Join-Path $root 'assets\strings.en.json')) | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $_.Name })
$diff = @(Compare-Object $ko $en | ForEach-Object { $_.InputObject })
Check ("strings.ko.json and strings.en.json have the same keys ($($ko.Count))") ($diff.Count -eq 0) ($diff -join ', ')
# every text a script asks for exists
$used = @{}
foreach ($f in $scripts) { foreach ($m in [regex]::Matches((Read-Text $f.FullName), "\(T '([A-Za-z0-9]+)'")) { $used[$m.Groups[1].Value] = (Rel $f.FullName) } }
$missing = @($used.Keys | Where-Object { $ko -notcontains $_ } | ForEach-Object { $_ + ' (' + $used[$_] + ')' })
Check ("texts the scripts ask for exist ($($used.Count))") ($missing.Count -eq 0) ($missing -join ', ')

# ---- 4. the script that goes into the pages parses (when Node.js is there)
$node = Get-Command node -ErrorAction SilentlyContinue
if ($node) {
  $bad = @(); $js = @(Get-ChildItem -LiteralPath (Join-Path $root 'scripts\js') -Filter '*.js' -File)
  foreach ($f in $js) { & $node.Source --check $f.FullName 2>$null | Out-Null; if ($LASTEXITCODE -ne 0) { $bad += (Rel $f.FullName) } }
  Check ("scripts\js parses ($($js.Count))") ($bad.Count -eq 0) ($bad -join ' | ')
} else { [Console]::Out.WriteLine('  note  Node.js not found: scripts\js was not parsed') }

# ---- 5. the documents point at files that exist
$bad = @(); $links = 0
$docs = Get-Files '*.md'
foreach ($f in $docs) {
  $text = Read-Text $f.FullName
  $dir = Split-Path -Parent $f.FullName
  foreach ($m in [regex]::Matches($text, '\]\(([^)\s]+)\)')) {
    $t = $m.Groups[1].Value
    if ($t -match '^(?i)(https?:|mailto:|#)') { continue }
    $t = ($t -split '#')[0]
    if (-not $t) { continue }
    $links++
    $p = Join-Path $dir ([Uri]::UnescapeDataString($t).Replace('/', '\'))
    if (-not (Test-Path -LiteralPath $p)) { $bad += ((Rel $f.FullName) + ' -> ' + $t) }
  }
}
Check ("links between the documents lead to files ($links)") ($bad.Count -eq 0) ($bad -join ' | ')
# paths written as `scripts\...`, `tests\...`, `examples\...`, `references/...`, `assets\...`, `docs\...`
$bad = @(); $paths = 0
foreach ($f in $docs) {
  if ($f.FullName -match '\\docs\\research\\') { continue }
  foreach ($m in [regex]::Matches((Read-Text $f.FullName), '`((?:scripts|tests|examples|references|assets|docs)[\\/][^`\s]*)`')) {
    $t = $m.Groups[1].Value.TrimEnd('.', ',', ')')
    if ($t.Contains('*') -or $t.Contains('<')) { continue }
    $paths++
    if (-not (Test-Path -LiteralPath (Join-Path $root $t.Replace('/', '\')))) { $bad += ((Rel $f.FullName) + ' -> ' + $t) }
  }
}
Check ("files the documents name exist ($paths)") ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 6. one version in three places; one name for the skill
$ver = ''
$verLine = (Read-Text (Join-Path $root 'VERSION')).Trim()
if ($verLine -match '^xl-html (\d+\.\d+\.\d+) \(\d{4}-\d{2}-\d{2}\)$') { $ver = $Matches[1] }
Check 'VERSION reads "xl-html x.y.z (yyyy-mm-dd)"' ([bool]$ver) $verLine
$vba = ''
if ((Read-Text (Join-Path $root 'scripts\vba\modXlHtml.bas')) -match 'Public Const XH_VERSION As String = "(\d+\.\d+\.\d+)"') { $vba = $Matches[1] }
Check 'XH_VERSION in modXlHtml.bas is the version of VERSION' ($ver -and $vba -eq $ver) "VERSION $ver / XH_VERSION $vba"
$top = ''
foreach ($line in ((Read-Text (Join-Path $root 'CHANGELOG.md')) -split "`n")) { if ($line -match '^## \[?v?(\d+\.\d+\.\d+)') { $top = $Matches[1]; break } }
Check 'the first entry of CHANGELOG.md is the version of VERSION' ($ver -and $top -eq $ver) "VERSION $ver / CHANGELOG $top"
$skill = ''
if ((Read-Text (Join-Path $root 'SKILL.md')) -match '(?m)^name:\s*(\S+)\s*$') { $skill = $Matches[1] }
$plugin = [string](((Read-Text (Join-Path $root '.claude-plugin\marketplace.json')) | ConvertFrom-Json).plugins[0].name)
Check 'SKILL.md and marketplace.json name the same skill' ($skill -and $skill -eq $plugin) "SKILL.md $skill / marketplace.json $plugin"

# ---- 7. the workbooks of the repository carry no account name and no folder of a PC
#         (Excel writes both on every save; examples\clear-info.ps1 takes them out)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$bad = @(); $books = @((Get-Files '*.xlsm') + (Get-Files '*.xlsx'))
foreach ($f in $books) {
  $zip = [IO.Compression.ZipFile]::OpenRead($f.FullName)
  try {
    foreach ($e in $zip.Entries) {
      if ($e.FullName -notmatch '\.(xml|rels)$') { continue }
      $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
      try { $text = $r.ReadToEnd() } finally { $r.Dispose() }
      if ($e.FullName -eq 'docProps/core.xml') {
        foreach ($m in [regex]::Matches($text, '<(dc:creator|cp:lastModifiedBy)>([^<]*)<')) {
          if ($m.Groups[2].Value -cne 'XLHTML-BD') { $bad += ((Rel $f.FullName) + ': ' + $m.Groups[1].Value) }
        }
      }
      if ($text -match 'absPath' -or $text -match '(?i)[A-Z]:\\Users\\') { $bad += ((Rel $f.FullName) + ': a folder of a PC in ' + $e.FullName) }
    }
  } finally { $zip.Dispose() }
}
Check ("workbooks carry no account name and no folder of a PC ($($books.Count))") ($bad.Count -eq 0) (($bad -join ' | ') + '   run examples\clear-info.ps1')

[Console]::Out.WriteLine('')
[Console]::Out.WriteLine("$($script:Count) checks, $($script:Fails) failed")
if ($script:Fails -gt 0) { exit 1 }
exit 0
