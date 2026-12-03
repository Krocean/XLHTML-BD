# Dot-source (after xl_core.ps1). Collects what a page consists of: the HTML file and the local files it
# refers to (style sheets, scripts, pictures, fonts, data). Plain ASCII on purpose (see xl_core.ps1).

$script:XlTextExt = @('.html', '.htm', '.css', '.js', '.mjs', '.svg')
# The kinds of files a name in script text is taken for. A page given as one HTML file: what its scripts load
# by name travels along only when the name ends like one of these (a page given as a folder travels whole).
$script:XlAssetRx = 'json|jsonl|ndjson|geojson|topojson|webmanifest|csv|tsv|txt|xml|md|yaml|yml|vtt|srt|' +
  'png|apng|jpe?g|jfif|gif|svg|webp|avif|ico|cur|bmp|tiff?|mp4|m4v|webm|ogv|mov|mp3|wav|ogg|oga|opus|flac|aac|m4a|' +
  'woff2?|ttf|otf|eot|js|mjs|cjs|css|html?|wasm|glb|gltf|obj|mtl|stl|ply|hdr|ktx2?|basis|glsl|frag|vert|wgsl|' +
  'bin|dat|data|pdf|map|zip|gz'
$script:XlBridgeFile = Join-Path (Split-Path -Parent $PSScriptRoot) 'js\xl-bridge.js'
$script:XlBridgeTags = '<script src="xl-snapshot.js"></script><script src="xl-bridge.js"></script>'

# The script that gives a page its "xl" object (the cells of the workbook), as text with LF line ends.
function Get-XlBridgeText {
  $t = [IO.File]::ReadAllText($script:XlBridgeFile, [Text.Encoding]::UTF8)
  return (($t -replace "`r`n", "`n") -replace "`r", "`n")
}

function Get-XlSha([byte[]]$Bytes) {
  $sha = [Security.Cryptography.SHA1]::Create()
  try { return (-join ($sha.ComputeHash($Bytes) | ForEach-Object { $_.ToString('x2') })) } finally { $sha.Dispose() }
}

# The references in a text: a list of @{ Ref; Script } (Script = found in script text, so only a guess).
function Find-XlRefs([string]$Text, [string]$Ext) {
  $out = New-Object Collections.ArrayList
  $add = { param($v, $guess) if ($v) { [void]$out.Add(@{ Ref = [string]$v; Script = [bool]$guess }) } }
  $first = { param($m) foreach ($i in 1..3) { if ($m.Groups[$i].Success) { return $m.Groups[$i].Value } }; return $null }
  if ($Ext -ne '.css' -and $Ext -ne '.js' -and $Ext -ne '.mjs') {
    foreach ($m in [regex]::Matches($Text, '(?is)[\s"''](?:src|href|poster|data-src|data|xlink:href)\s*=\s*(?:"([^"]*)"|''([^'']*)''|([^\s"''>]+))')) { & $add (& $first $m) $false }
    foreach ($m in [regex]::Matches($Text, '(?is)[\s"'']srcset\s*=\s*(?:"([^"]*)"|''([^'']*)'')')) {
      foreach ($part in ((& $first $m) -split ',')) { $u = ($part.Trim() -split '\s+')[0]; & $add $u $false }
    }
  }
  if ($Ext -ne '.js' -and $Ext -ne '.mjs') {
    foreach ($m in [regex]::Matches($Text, '(?i)url\(\s*(?:"([^"]*)"|''([^'']*)''|([^)\s"'']+))\s*\)')) { & $add (& $first $m) $false }
    foreach ($m in [regex]::Matches($Text, '(?i)@import\s+(?:"([^"]+)"|''([^'']+)'')')) { & $add (& $first $m) $false }
  }
  if ($Ext -ne '.css') {
    foreach ($m in [regex]::Matches($Text, '(?:\bfrom|\bimport)\s*\(?\s*(?:"(\.{0,2}/[^"\r\n]+)"|''(\.{0,2}/[^''\r\n]+)'')')) { & $add (& $first $m) $true }
    foreach ($m in [regex]::Matches($Text, '(?i)["''`]((?:\.{0,2}/)?[\w\-.~%@ /]{1,200}\.(?:' + $script:XlAssetRx + '))(?:[?#][^"''`\r\n]*)?["''`]')) { & $add $m.Groups[1].Value $true }
  }
  return $out
}

# A page: Kind 'bundle' (files that travel inside the workbook) or 'url' (an address that is opened live).
function Get-XlBundle {
  param([Parameter(Mandatory)][string]$Path, [switch]$WholeFolder, [switch]$Link)
  $b = [pscustomobject]@{
    Kind = 'bundle'; Source = $Path; Entry = ''; Title = ''; Root = ''; Hash = ''; Bytes = [long]0
    Cells = $false                                   # the page uses the cells of the workbook (data-xl, xl.get ...)
    Files = (New-Object Collections.ArrayList)       # @{ Rel; Bytes }
    Remote = (New-Object Collections.ArrayList)      # addresses on the internet the page uses
    Missing = (New-Object Collections.ArrayList)     # local files the page names that are not there
    Outside = (New-Object Collections.ArrayList)     # local files outside the page's folder (not taken)
    NonAscii = (New-Object Collections.ArrayList)    # file names a Mac may not be able to write
    NeedsServer = $false                             # the page loads local files by script (not possible from file://)
  }
  if ($Path -match '^(?i)https?://') {
    $b.Kind = 'url'; $b.Entry = $Path; $b.Title = $Path
    $b.Hash = (Get-XlSha ([Text.Encoding]::UTF8.GetBytes($Path))).Substring(0, 16)
    return $b
  }
  $entryFull = $null
  if (Test-Path -LiteralPath $Path -PathType Container) {
    $root = (Get-Item -LiteralPath $Path).FullName.TrimEnd('\')
    $WholeFolder = $true
    foreach ($n in 'index.html', 'index.htm') { if (-not $entryFull -and (Test-Path -LiteralPath (Join-Path $root $n))) { $entryFull = Join-Path $root $n } }
    if (-not $entryFull) {
      $h = @(Get-ChildItem -LiteralPath $root -File | Where-Object { $_.Extension -match '^(?i)\.html?$' })
      if ($h.Count -eq 1) { $entryFull = $h[0].FullName } else { throw ('NO-ENTRY|' + $root) }
    }
  } else {
    $entryFull = (Get-Item -LiteralPath $Path).FullName
    $root = (Split-Path -Parent $entryFull).TrimEnd('\')
  }
  $b.Root = $root
  $seen = New-Object 'Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
  $queue = New-Object Collections.Queue
  $take = {
    param([string]$full, [string]$rel)
    if ($seen.ContainsKey($full)) { return }
    $bytes = Read-XlBytes $full
    $item = @{ Rel = $rel; Bytes = $bytes; Full = $full }
    $seen[$full] = $item
    [void]$b.Files.Add($item)
    $b.Bytes += $bytes.Length
    if ($script:XlTextExt -contains [IO.Path]::GetExtension($full).ToLowerInvariant()) { $queue.Enqueue($item) }
  }
  $entryRel = $entryFull.Substring($root.Length + 1).Replace('\', '/')
  & $take $entryFull $entryRel
  $b.Entry = $entryRel
  if ($WholeFolder) {
    foreach ($f in [IO.Directory]::EnumerateFiles($root, '*', [IO.SearchOption]::AllDirectories)) {
      $rel = $f.Substring($root.Length + 1).Replace('\', '/')
      if ($rel -match '(^|/)(\.git|node_modules|\.svn|__pycache__)/') { continue }
      $name = [IO.Path]::GetFileName($f)
      if ($name -match '^(~\$|\.DS_Store$|Thumbs\.db$|desktop\.ini$)' -or $name -match '(?i)\.(xlsx|xlsm|xlsb|xls|pptx|pptm|docx|docm|lnk|tmp)$') { continue }
      & $take $f $rel
    }
  }
  $loads = $false; $modules = $false; $scriptFiles = 0
  while ($queue.Count -gt 0) {
    $item = $queue.Dequeue()
    $ext = [IO.Path]::GetExtension($item.Full).ToLowerInvariant()
    $text = [Text.Encoding]::UTF8.GetString($item.Bytes)
    if ($ext -ne '.css') {
      if ($text -match '\bfetch\s*\(|XMLHttpRequest|new\s+(Shared)?Worker\s*\(|importScripts\s*\(|\bimport\s*\(') { $loads = $true }
      if ($text -match '(?is)<script[^>]*\btype\s*=\s*["'']?module[^>]*\bsrc\s*=' -or $text -match '(?is)<script[^>]*\bsrc\s*=[^>]*\btype\s*=\s*["'']?module') { $modules = $true }
    }
    $fromDir = Split-Path -Parent $item.Full
    foreach ($r in (Find-XlRefs $text $ext)) {
      $ref = $r.Ref.Trim()
      if (-not $ref -or $ref.StartsWith('#') -or $ref.Contains('{') -or $ref.Contains('$')) { continue }
      if ($ref -match '^(?i)(https?:)?//') { if (-not $r.Script -and -not $b.Remote.Contains($ref)) { [void]$b.Remote.Add($ref) }; continue }
      if ($ref -match '^(?i)[a-z][a-z0-9+.\-]*:') { continue }
      $ref = ($ref -split '[?#]')[0]
      if (-not $ref) { continue }
      try { $ref = [Uri]::UnescapeDataString($ref) } catch {}
      if ($ref -match '[<>|*"\x00-\x1F]') { continue }
      # A name in a style sheet or an import counts from that file; a name a script hands to fetch() and the
      # like counts from the page. A name found in script text is tried both ways.
      $bases = @($fromDir)
      if ($ref.StartsWith('/')) { $bases = @($root) } elseif ($r.Script -and $fromDir -ne $root) { $bases = @($fromDir, $root) }
      $found = $false
      foreach ($base in $bases) {
        try { $full = [IO.Path]::GetFullPath((Join-Path $base ($ref.TrimStart('/').Replace('/', '\')))) } catch { continue }
        if (-not $full.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) {
          if (-not $r.Script -and (Test-Path -LiteralPath $full -PathType Leaf) -and -not $b.Outside.Contains($full)) { [void]$b.Outside.Add($full) }
          $found = $true
          continue
        }
        if (Test-Path -LiteralPath $full -PathType Leaf) {
          if ($r.Script) { $scriptFiles++ }
          & $take $full ($full.Substring($root.Length + 1).Replace('\', '/'))
          $found = $true
          break
        }
        if (Test-Path -LiteralPath $full) { $found = $true }
      }
      if (-not $found -and -not $r.Script -and -not $b.Missing.Contains($ref)) { [void]$b.Missing.Add($ref) }
    }
  }
  $b.NeedsServer = ($modules -or ($loads -and ($scriptFiles -gt 0 -or $WholeFolder -and $b.Files.Count -gt 1)))
  # The cells of the workbook. On the sheet (Windows) every page gets the "xl" object from the workbook itself.
  # A page that uses it also carries the script as a file, and loads it first: that is how it gets the values
  # of the cells when it is opened in a browser (Excel for Mac).
  $uses = [bool]$Link
  if (-not $uses) {
    foreach ($f in $b.Files) {
      if (@('.html', '.htm', '.js', '.mjs') -notcontains [IO.Path]::GetExtension($f.Rel).ToLowerInvariant()) { continue }
      $t = [Text.Encoding]::UTF8.GetString($f.Bytes)
      if ($t -match '(?i)[\s"'']data-xl(-table|-var|-class|-show)?\s*=' -or $t -match '(?<![\w.$])xl\.(get|set|text|watch|table|append|goalSeek|onSelect|select|bind|live)\b' -or $t -match '\bwindow\.xl\b') { $uses = $true; break }
    }
  }
  if ($uses) {
    $b.Cells = $true
    $dir = ''; $k = $b.Entry.LastIndexOf('/'); if ($k -ge 0) { $dir = $b.Entry.Substring(0, $k + 1) }
    $have = @{}; foreach ($f in $b.Files) { $have[$f.Rel.ToLowerInvariant()] = $true }
    if (-not $have.ContainsKey(($dir + 'xl-bridge.js').ToLowerInvariant())) {
      $nb = [Text.Encoding]::UTF8.GetBytes((Get-XlBridgeText))
      [void]$b.Files.Add(@{ Rel = $dir + 'xl-bridge.js'; Bytes = $nb; Full = $script:XlBridgeFile }); $b.Bytes += $nb.Length
    }
    if (-not $have.ContainsKey(($dir + 'xl-snapshot.js').ToLowerInvariant())) {
      # the place of the cell values; the workbook writes them here when the page is opened in a browser
      $nb = [Text.Encoding]::ASCII.GetBytes('window.__xlSnapshot=window.__xlSnapshot||{};')
      [void]$b.Files.Add(@{ Rel = $dir + 'xl-snapshot.js'; Bytes = $nb; Full = '' }); $b.Bytes += $nb.Length
    }
    $eb = [byte[]]$b.Files[0].Bytes
    $utf16 = ($eb.Length -ge 2 -and (($eb[0] -eq 0xFF -and $eb[1] -eq 0xFE) -or ($eb[0] -eq 0xFE -and $eb[1] -eq 0xFF)))
    # one character per byte, so that a place in the text is a place in the file
    $latin = [Text.Encoding]::GetEncoding(28591).GetString($eb)
    if (-not $utf16 -and $latin -notmatch '(?i)<script[^>]*\bsrc\s*=\s*["'']?[^"''>]*xl-bridge\.js') {
      $scan = [regex]::Replace($latin, '(?s)<!--.*?-->', [Text.RegularExpressions.MatchEvaluator] { param($m) (' ' * $m.Length) })
      $m = [regex]::Match($scan, '(?i)<script[\s>]')
      if ($m.Success) { $pos = $m.Index }
      else {
        $m = [regex]::Match($scan, '(?i)</head\s*>')
        if ($m.Success) { $pos = $m.Index }
        else {
          $m = [regex]::Match($scan, '(?i)<body(\s[^>]*)?>')
          if ($m.Success) { $pos = $m.Index + $m.Length } else { $pos = $eb.Length }
        }
      }
      $tag = [Text.Encoding]::ASCII.GetBytes($script:XlBridgeTags)
      $nb = New-Object byte[] ($eb.Length + $tag.Length)
      [Array]::Copy($eb, 0, $nb, 0, $pos)
      [Array]::Copy($tag, 0, $nb, $pos, $tag.Length)
      [Array]::Copy($eb, $pos, $nb, $pos + $tag.Length, $eb.Length - $pos)
      $b.Files[0].Bytes = $nb
      $b.Bytes += $tag.Length
    }
  }
  # title
  $html = [Text.Encoding]::UTF8.GetString($b.Files[0].Bytes)
  $m = [regex]::Match($html, '(?is)<title[^>]*>(.*?)</title>')
  if ($m.Success) { $b.Title = ([Net.WebUtility]::HtmlDecode($m.Groups[1].Value) -replace '\s+', ' ').Trim() }
  if (-not $b.Title) { $b.Title = [IO.Path]::GetFileNameWithoutExtension($entryFull) }
  if ($b.Title.Length -gt 120) { $b.Title = $b.Title.Substring(0, 120) }
  # A Mac writes file names through an older interface: the page file itself gets a plain name when it has
  # other letters; other files keep their names (the page refers to them) and are reported.
  if ($b.Entry -match '[^\x20-\x7E]') {
    $dir = ''; $k = $b.Entry.LastIndexOf('/'); if ($k -ge 0) { $dir = $b.Entry.Substring(0, $k + 1) }
    $new = $dir + 'index.html'; $n = 1
    while (@($b.Files | Where-Object { $_.Rel -ieq $new }).Count -gt 0) { $n++; $new = $dir + "index$n.html" }
    $b.Files[0].Rel = $new; $b.Entry = $new
  }
  foreach ($f in $b.Files) { if ($f.Rel -match '[^\x20-\x7E]') { [void]$b.NonAscii.Add($f.Rel) } }
  # fingerprint of the files (the name of the folder they are written to on the viewer's computer)
  $ms = New-Object IO.MemoryStream
  foreach ($f in ($b.Files | Sort-Object { $_.Rel })) {
    $nb = [Text.Encoding]::UTF8.GetBytes($f.Rel + "`n" + $f.Bytes.Length + "`n"); $ms.Write($nb, 0, $nb.Length)
    $hb = [Text.Encoding]::ASCII.GetBytes((Get-XlSha $f.Bytes)); $ms.Write($hb, 0, $hb.Length)
  }
  $b.Hash = (Get-XlSha $ms.ToArray()).Substring(0, 16)
  $ms.Dispose()
  return $b
}
