<#
.SYNOPSIS
  Takes the name of the Office account and the folder of this PC out of the example workbooks, so that the
  files of the repository carry neither. Excel writes both into every workbook it saves: the author and the
  last author (docProps\core.xml) and the folder the file was saved in (xl\workbook.xml). The organization
  Office was set up for (docProps\app.xml) goes out with them.
  build-examples.ps1 runs this after building; tests\check-static.ps1 checks the result. Needs no Excel.
  A file that is already clean is left as it is.
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File examples\clear-info.ps1
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File examples\clear-info.ps1 -Path C:\work\mine.xlsm
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
param(
  [string[]]$Path = @($PSScriptRoot),
  [string]$Name = 'XLHTML-BD'
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object Text.UTF8Encoding($false)
$stamp = New-Object DateTimeOffset(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
$absPath = '<mc:AlternateContent[^>]*>\s*<mc:Choice[^>]*>\s*<x15ac:absPath[^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>'

function Edit-Part([string]$Part, [string]$Text) {
  if ($Part -eq 'docProps/core.xml') {
    $safe = [Security.SecurityElement]::Escape($Name)
    $Text = [regex]::Replace($Text, '(<dc:creator>)[^<]*(</dc:creator>)', ('${1}' + $safe + '${2}'))
    $Text = [regex]::Replace($Text, '(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)', ('${1}' + $safe + '${2}'))
  }
  # the organization Office was set up for (empty on a PC at home)
  if ($Part -eq 'docProps/app.xml') { $Text = [regex]::Replace($Text, '(<Company>)[^<]*(</Company>)', '${1}${2}') }
  if ($Part -eq 'xl/workbook.xml') { $Text = [regex]::Replace($Text, $absPath, '') }
  return $Text
}
function Read-Entry($Stream) {
  $ms = New-Object IO.MemoryStream
  $Stream.CopyTo($ms)
  return $utf8.GetString($ms.ToArray())
}
function Clear-Info([string]$File) {
  # first only read: a clean file is not written again
  $todo = @()
  $zip = [IO.Compression.ZipFile]::OpenRead($File)
  try {
    foreach ($part in 'docProps/core.xml', 'docProps/app.xml', 'xl/workbook.xml') {
      $e = $zip.GetEntry($part)
      if (-not $e) { continue }
      $s = $e.Open()
      try { $old = Read-Entry $s } finally { $s.Dispose() }
      if ((Edit-Part $part $old) -cne $old) { $todo += $part }
    }
  } finally { $zip.Dispose() }
  if ($todo.Count -eq 0) { return $false }
  $zip = [IO.Compression.ZipFile]::Open($File, [IO.Compression.ZipArchiveMode]::Update)
  try {
    foreach ($part in $todo) {
      $e = $zip.GetEntry($part)
      $s = $e.Open()
      try {
        $new = $utf8.GetBytes((Edit-Part $part (Read-Entry $s)))
        $s.SetLength(0)
        $s.Write($new, 0, $new.Length)
      } finally { $s.Dispose() }
      $e.LastWriteTime = $stamp
    }
  } finally { $zip.Dispose() }
  return $true
}

$files = @()
foreach ($p in $Path) {
  if (Test-Path -LiteralPath $p -PathType Container) {
    $files += @(Get-ChildItem -LiteralPath $p -File | Where-Object { $_.Extension -in '.xlsm', '.xlsx' } | ForEach-Object { $_.FullName })
  } elseif (Test-Path -LiteralPath $p -PathType Leaf) {
    $files += (Get-Item -LiteralPath $p).FullName
  } else {
    [Console]::Out.WriteLine("  not found  $p")
    exit 1
  }
}
foreach ($f in $files) {
  $done = Clear-Info $f
  [Console]::Out.WriteLine(('  ' + $(if ($done) { 'cleared' } else { 'clean  ' }) + '  ' + (Split-Path -Leaf $f)))
}
exit 0
