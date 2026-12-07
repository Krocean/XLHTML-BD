<#
.SYNOPSIS
  What can be checked without Excel, in a few seconds: the scripts parse, the code files are plain ASCII, the
  batch file has the line ends cmd.exe wants, the VBA modules keep apart what only Excel for Windows and what
  only Excel for Mac can compile, the C# compiles the way the scripts compile it, the texts of both languages
  have the same keys and a place for every value, the documents point at files and headings that exist and
  give the same commands in both languages, the places that name the version agree, and the workbooks of the
  repository carry no account name, no organization and no folder of a PC.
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
function Note([string]$Text) { [Console]::Out.WriteLine("  note  $Text") }
# The files of the repository. Left out: .git, and the folders tools leave in a working copy (.gitignore names
# them). Looked for below the repository only, so that a copy that itself lies in such a folder is still checked.
function Get-Files([string]$Pattern) {
  return @(Get-ChildItem -LiteralPath $root -Recurse -File -Filter $Pattern -Force | Where-Object { $_.FullName.Substring($root.Length) -notmatch '\\(\.git|\.claude|\.playwright-mcp|node_modules)\\' })
}
function Rel([string]$Full) { return $Full.Substring($root.Length).TrimStart('\') }
function Read-Text([string]$Path) { return [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) }
# at most the first six of a list of findings
function Few($List) {
  $l = @($List | Select-Object -Unique)
  if ($l.Count -le 6) { return ($l -join ' | ') }
  return ((@($l[0..5]) -join ' | ') + ' | and ' + ($l.Count - 6) + ' more')
}

# ---- 1. every script parses
$bad = @()
$scripts = Get-Files '*.ps1'
foreach ($f in $scripts) {
  $tokens = $null; $errors = $null
  [void][Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
  if ($errors -and $errors.Count -gt 0) { $bad += ((Rel $f.FullName) + ': ' + $errors[0].Message) }
}
Check ("PowerShell scripts parse ($($scripts.Count))") ($bad.Count -eq 0) ($bad -join ' | ')

# ---- 2. code files are plain ASCII, VBA lines are short enough, batch files have the line ends of Windows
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
# cmd.exe reads a batch file with CR LF line ends; with LF alone it can lose its place in the file. Git gives
# every other text file LF on every system and leaves batch files as they are: .gitattributes says so.
$bad = @(); $cmds = Get-Files '*.cmd'
foreach ($f in $cmds) {
  $bytes = [IO.File]::ReadAllBytes($f.FullName)
  for ($i = 0; $i -lt $bytes.Length; $i++) {
    $lone = ($bytes[$i] -eq 10 -and ($i -eq 0 -or $bytes[$i - 1] -ne 13)) -or ($bytes[$i] -eq 13 -and ($i + 1 -ge $bytes.Length -or $bytes[$i + 1] -ne 10))
    if ($lone) { $bad += ((Rel $f.FullName) + ' (byte ' + $i + ')'); break }
  }
}
Check ("batch files end every line with CR LF ($($cmds.Count))") ($bad.Count -eq 0) ($bad -join ' | ')
$attr = @((Read-Text (Join-Path $root '.gitattributes')) -split "`n" | ForEach-Object { $_.Trim() })
$lf = @($attr | Where-Object { $_ -match '^\*\s+(.*\s)?text=auto(\s.*)?$' -and $_ -match '\seol=lf(\s|$)' }).Count -gt 0
$asIs = @($attr | Where-Object { $_ -match '^\*\.cmd\s+(.*\s)?(-text|eol=crlf)(\s|$)' }).Count -gt 0
Check '.gitattributes gives text files LF and leaves batch files as they are' ($lf -and $asIs) '"* text=auto eol=lf" and "*.cmd -text" are both needed'

# ---- 3. VBA: what Excel for Mac compiles and what Excel for Windows compiles
#         A Mac compiles the common code and the first part of "#If Mac Then"; Windows compiles the common code
#         and the "#Else" part. A line one of them compiles must not need a name only the other one has: Excel
#         then stops with "Sub or Function not defined" on the system the code was not written on. No Excel is
#         needed to see it.
$badIf = @(); $badDecl = @(); $badJoin = @(); $badName = @(); $declares = 0
$defs = @{}                                   # a name of the modules -> who has it: @{ mac; win }
$rows = New-Object Collections.ArrayList      # every line somebody compiles
function Add-VbaName($Table, [string]$Name, [string]$On) {
  $k = $Name.ToLowerInvariant()
  if (-not $Table.ContainsKey($k)) { $Table[$k] = @{ mac = $false; win = $false } }
  if ($On -ne 'win') { $Table[$k].mac = $true }
  if ($On -ne 'mac') { $Table[$k].win = $true }
}
# "a As Long, b(1 To 3) As String, Optional ByVal c" -> a, b, c   (a comma inside brackets does not count)
function Get-VbaNames([string]$List) {
  $names = @(); $depth = 0; $piece = ''
  foreach ($ch in ($List + ',').ToCharArray()) {
    if ($ch -eq '(') { $depth++ } elseif ($ch -eq ')') { $depth-- }
    if ($ch -eq ',' -and $depth -le 0) {
      if ($piece -match '^\s*(?:(?:Optional|ByVal|ByRef|ParamArray|WithEvents)\s+)*([A-Za-z_]\w*)') { $names += $Matches[1] }
      $piece = ''
    } else { $piece += $ch }
  }
  return $names
}
# Who compiles the part of a "#If" that starts with this condition ('' = "#Else"): 'mac', 'win', 'both', 'none'.
function Get-VbaBranch($Frame, [string]$Cond) {
  $c = ($Cond -replace '\s+', ' ').Trim()
  $on = 'both'
  if ($c -match '^Mac$') { $on = 'mac'; $Frame.Mac = $true }
  elseif ($c -match '^Not Mac$') { $on = 'win'; $Frame.NotMac = $true }
  elseif ($Frame.Mac -and $Frame.NotMac) { $on = 'none' }
  elseif ($Frame.Mac) { $on = 'win' }
  elseif ($Frame.NotMac) { $on = 'mac' }
  elseif ($c -match '\bMac\b') { Note ('a condition with Mac that is not followed: #If ' + $c) }
  # a part inside a part only one of them compiles stays with that one
  if ($Frame.Outer -ne 'both') { if ($on -eq 'both' -or $on -eq $Frame.Outer) { $on = $Frame.Outer } else { $on = 'none' } }
  return $on
}
$vbaFiles = @((Get-Files '*.bas') + (Get-Files '*.cls'))
foreach ($f in $vbaFiles) {
  $rel = Rel $f.FullName
  $raw = @((Read-Text $f.FullName) -split "`n" | ForEach-Object { $_.TrimEnd("`r") })
  $stack = New-Object Collections.ArrayList   # one entry for each "#If" that is open
  $on = 'both'; $locals = @{}; $inProc = $false; $block = ''
  $i = 0
  while ($i -lt $raw.Count) {
    $no = $i + 1
    # the line without its texts and without its comment
    $s = [regex]::Replace($raw[$i], '"[^"]*"', '""')
    $c = $s.IndexOf("'")
    if ($s -match '^\s*Rem(\s|$)') { $c = 0 }
    $code = $s; if ($c -ge 0) { $code = $s.Substring(0, $c) }
    # a statement that goes on in the next line (" _"): taken as one line
    $joined = 0
    while ($c -lt 0 -and $code -match '^(.*\s)_\s*$') {
      $code = $Matches[1]
      $next = ''; if ($i + 1 -lt $raw.Count) { $next = $raw[$i + 1].Trim() }
      if ($next -eq '' -or $next.StartsWith("'") -or $next.StartsWith('#')) { $badJoin += ($rel + ':' + ($i + 1) + ' goes on with _ but the next line is empty, a comment or a # line'); break }
      $i++; $joined++
      $s = [regex]::Replace($raw[$i], '"[^"]*"', '""')
      $c = $s.IndexOf("'")
      if ($c -ge 0) { $code += $s.Substring(0, $c) } else { $code += $s }
    }
    if ($joined -gt 24) { $badJoin += ($rel + ':' + $no + ' more than 25 lines joined with _') }
    if ($c -ge 0 -and $raw[$i] -match '\s_\s*$') { $badJoin += ($rel + ':' + ($i + 1) + ' a comment ends with _ (the next line becomes a comment too)') }
    $i++
    $t = $code.Trim()
    if ($t -eq '') { continue }

    # the lines of conditional compiling
    if ($t.StartsWith('#')) {
      $top = $null; if ($stack.Count -gt 0) { $top = $stack[$stack.Count - 1] }
      if ($t -match '^#\s*If\s+(.+?)\s+Then$') {
        $top = @{ Line = $no; Outer = $on; Mac = $false; NotMac = $false; Else = $false; Vba7 = ($Matches[1].Trim() -match '^VBA7$'); Old = $false }
        [void]$stack.Add($top)
        $on = Get-VbaBranch $top $Matches[1]
      } elseif ($t -match '^#\s*ElseIf\s+(.+?)\s+Then$') {
        if (-not $top) { $badIf += ($rel + ':' + $no + ' #ElseIf without #If') }
        elseif ($top.Else) { $badIf += ($rel + ':' + $no + ' #ElseIf after the #Else of line ' + $top.Line) }
        else { $on = Get-VbaBranch $top $Matches[1] }
      } elseif ($t -match '^#\s*Else$') {
        if (-not $top) { $badIf += ($rel + ':' + $no + ' #Else without #If') }
        elseif ($top.Else) { $badIf += ($rel + ':' + $no + ' a second #Else for the #If of line ' + $top.Line) }
        else { $top.Else = $true; $top.Old = $top.Vba7; $on = Get-VbaBranch $top '' }
      } elseif ($t -match '^#\s*End\s+If$') {
        if (-not $top) { $badIf += ($rel + ':' + $no + ' #End If without #If') } else { $on = $top.Outer; $stack.RemoveAt($stack.Count - 1) }
      } elseif ($t -notmatch '^#\s*Const\s') {
        $badIf += ($rel + ':' + $no + ' not understood: ' + $t)
      }
      continue
    }
    if ($on -eq 'none') { continue }

    $kind = 'code'
    if ($t -match '^(?:(?:Public|Private)\s+)?Declare\s+(PtrSafe\s+)?(?:Function|Sub)\s+(\w+)\s+Lib\b') {
      # a function of the system: PtrSafe (Excel of 64 bits compiles no other), and in the part of its system
      $declares++; $kind = 'types'
      $name = $Matches[2]; $ptr = [bool]$Matches[1]
      $lib = ''; if ($raw[$no - 1] -match '\bLib\s+"([^"]*)"') { $lib = $Matches[1] }
      $old = @($stack | Where-Object { $_.Old }).Count -gt 0     # the "#Else" of "#If VBA7": for Excel 2007 and older
      if (-not $ptr -and -not $old) { $badDecl += ($rel + ':' + $no + ' ' + $name + ' has no PtrSafe') }
      if ($lib -match '/|\.dylib$') {
        if ($on -ne 'mac') { $badDecl += ($rel + ':' + $no + ' ' + $name + ' (' + $lib + ') is outside "#If Mac"') }
      } elseif ($on -ne 'win') { $badDecl += ($rel + ':' + $no + ' ' + $name + ' (' + $lib + ') is not in the Windows part of "#If Mac"') }
      Add-VbaName $defs $name $on
    } elseif ($block) {
      if ($t -match ('^End\s+' + $block + '$')) { $block = '' }
      elseif ($block -eq 'Enum') { if ($t -match '^([A-Za-z_]\w*)') { Add-VbaName $defs $Matches[1] $on } }
      else { $kind = 'types' }
    } elseif (-not $inProc -and $t -match '^(?:(?:Public|Private)\s+)?(Type|Enum)\s+(\w+)$') {
      $block = $Matches[1]
      Add-VbaName $defs $Matches[2] $on
    } elseif ($t -match '^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)\s*(.*)$') {
      $inProc = $true; $locals = @{}
      Add-VbaName $defs $Matches[1] $on
      $rest = $Matches[2]
      if ($rest.StartsWith('(')) {
        # what stands between the brackets: the names the procedure is given
        $depth = 0; $end = -1
        for ($k = 0; $k -lt $rest.Length; $k++) {
          if ($rest[$k] -eq '(') { $depth++ } elseif ($rest[$k] -eq ')') { $depth--; if ($depth -eq 0) { $end = $k; break } }
        }
        if ($end -gt 1) { foreach ($nm in (Get-VbaNames $rest.Substring(1, $end - 1))) { Add-VbaName $locals $nm $on } }
      }
    } elseif ($t -match '^End\s+(Sub|Function|Property)$') {
      [void]$rows.Add(@{ File = $rel; No = $no; Code = $t; On = $on; Kind = $kind; Locals = $locals })
      $inProc = $false; $locals = @{}
      continue
    } elseif ($inProc) {
      # the names of the procedure itself: labels, Dim, Static, Const
      if ($t -match '^([A-Za-z_]\w*):(?!=)') { Add-VbaName $locals $Matches[1] $on }
      foreach ($st in ($t -split ':(?!=)')) {
        if ($st.Trim() -match '^(?:Dim|Static|Const)\s+(.+)$') { foreach ($nm in (Get-VbaNames $Matches[1])) { Add-VbaName $locals $nm $on } }
      }
    } elseif ($t -match '^(?:(?:Public|Private|Global|Dim)\s+(?:Const\s+)?|Const\s+)(.+)$') {
      # variables and constants of the module
      foreach ($nm in (Get-VbaNames $Matches[1])) { Add-VbaName $defs $nm $on }
    }
    [void]$rows.Add(@{ File = $rel; No = $no; Code = $t; On = $on; Kind = $kind; Locals = $locals })
  }
  foreach ($open in $stack) { $badIf += ($rel + ':' + $open.Line + ' #If without #End If') }
}
Check ("VBA: every #If has its #End If ($($vbaFiles.Count))") ($badIf.Count -eq 0) (Few $badIf)
Check ("VBA: functions of the system are PtrSafe and stand in the part of their system ($declares)") ($badDecl.Count -eq 0) (Few $badDecl)
Check 'VBA: lines joined with _ are whole' ($badJoin.Count -eq 0) (Few $badJoin)
# every name a line uses: its procedure or the modules must have it for whoever compiles the line.
# Not looked at: what follows a dot (a member of an object) and the name of a value given by name (x:=1).
$reName = New-Object regex '(?<![\w.])[A-Za-z_]\w*\b(?!\s*:=)'
$reType = New-Object regex '\bAs\s+(?:New\s+)?([A-Za-z_]\w*)'
foreach ($r in $rows) {
  $who = @('mac', 'win'); if ($r.On -ne 'both') { $who = @($r.On) }
  $found = if ($r.Kind -eq 'types') { $reType.Matches($r.Code) } else { $reName.Matches($r.Code) }
  foreach ($m in $found) {
    $nm = $m.Value; if ($r.Kind -eq 'types') { $nm = $m.Groups[1].Value }
    $k = $nm.ToLowerInvariant()
    $g = $defs[$k]; $l = $r.Locals[$k]
    if (-not $g -and -not $l) { continue }      # a name of VBA or of Excel
    foreach ($q in $who) {
      if (($l -and $l[$q]) -or ($g -and $g[$q])) { continue }
      $sys = 'Excel for Mac'; $other = 'Windows'
      if ($q -eq 'win') { $sys = 'Excel for Windows'; $other = 'Mac' }
      $badName += ($r.File + ':' + $r.No + ' ' + $nm + ' (' + $sys + ' compiles the line, only the ' + $other + ' part has the name)')
    }
  }
}
Check ("VBA: no line needs a name only the other system has ($($rows.Count) lines)") ($badName.Count -eq 0) (Few $badName)

# ---- 4. the C# the scripts compile when they start compiles here
#         Windows PowerShell 5.1 has the compiler of C# 5 and takes a warning for an error. Compiled with the
#         very options of the Add-Type line that names the file. Nothing of the compiled code is run.
$cs = Get-Files '*.cs'
if ($PSVersionTable.PSVersion.Major -le 5) {
  $bad = @(); $how = @{}
  foreach ($f in $scripts) {
    foreach ($line in ((Read-Text $f.FullName) -split "`n")) {
      if ($line -notmatch "Add-Type\s+-TypeDefinition\b.*?'(?:[^'\\]*\\)*([^'\\]+\.cs)'(.*)$") { continue }
      $opt = @{}
      $rest = $Matches[2]; $csName = $Matches[1].ToLowerInvariant()
      if ($rest -match '-ReferencedAssemblies\s+([A-Za-z0-9_.]+(?:\s*,\s*[A-Za-z0-9_.]+)*)') { $opt.ReferencedAssemblies = @($Matches[1] -split '\s*,\s*') }
      if ($rest -match '-IgnoreWarnings\b') { $opt.IgnoreWarnings = $true }
      $how[$csName] = $opt
    }
  }
  foreach ($f in $cs) {
    $opt = @{}; if ($how.ContainsKey($f.Name.ToLowerInvariant())) { $opt = $how[$f.Name.ToLowerInvariant()] }
    # (the compiler names its own temporary file, in the folder of the user: only the line is kept)
    try { Add-Type -TypeDefinition (Read-Text $f.FullName) @opt } catch { $bad += ((Rel $f.FullName) + ': ' + (((([string]$_.Exception.Message) -split "`n")[0].Trim()) -replace '^.*?\.cs\((\d+)\)\s*:\s*', 'line $1: ')) }
  }
  Check ("C# compiles as the scripts compile it ($($cs.Count))") ($bad.Count -eq 0) (Few $bad)
} else { Note 'not Windows PowerShell 5.1: the C# files were not compiled (the scripts run in 5.1, which has an older compiler)' }

# ---- 5. JSON files read; both languages have the same texts, with a place for every value
$bad = @(); $jsons = Get-Files '*.json'
foreach ($f in $jsons) { try { [void]((Read-Text $f.FullName) | ConvertFrom-Json) } catch { $bad += (Rel $f.FullName) } }
Check ("JSON files read ($($jsons.Count))") ($bad.Count -eq 0) ($bad -join ' | ')
$texts = @{}
foreach ($lang in 'ko', 'en') { $texts[$lang] = (Read-Text (Join-Path $root "assets\strings.$lang.json")) | ConvertFrom-Json }
$ko = @($texts.ko.PSObject.Properties | ForEach-Object { $_.Name })
$en = @($texts.en.PSObject.Properties | ForEach-Object { $_.Name })
$diff = @(Compare-Object $ko $en | ForEach-Object { $_.InputObject })
Check ("strings.ko.json and strings.en.json have the same keys ($($ko.Count))") ($diff.Count -eq 0) ($diff -join ', ')
# a key written twice: PowerShell keeps the second text and says nothing
$bad = @()
foreach ($lang in 'ko', 'en') {
  $seen = @{}
  foreach ($m in [regex]::Matches((Read-Text (Join-Path $root "assets\strings.$lang.json")), '(?m)^\s*"([^"\\]+)"\s*:')) {
    $k = $m.Groups[1].Value
    if ($seen.ContainsKey($k)) { $bad += "strings.$lang.json: $k" } else { $seen[$k] = 1 }
  }
}
Check 'no text is there twice in one language' ($bad.Count -eq 0) (Few $bad)
# every text a script asks for exists
$used = @{}
foreach ($f in $scripts) { foreach ($m in [regex]::Matches((Read-Text $f.FullName), "\(T '([A-Za-z0-9]+)'")) { $used[$m.Groups[1].Value] = (Rel $f.FullName) } }
$missing = @($used.Keys | Where-Object { $ko -notcontains $_ } | ForEach-Object { $_ + ' (' + $used[$_] + ')' })
Check ("texts the scripts ask for exist ($($used.Count))") ($missing.Count -eq 0) ($missing -join ', ')
# the places for values ({0}, {1} ...) are the same in both languages, and every "T 'key' value ..." of a script
# gives as many values as the text has places. A text that is given values must also be one that .NET can
# fill in: a single "{" in it stops the script with an error, and only on the path that shows this text.
$bad = @()
function Get-Places([string]$Text) { return @([regex]::Matches($Text, '\{(\d+)') | ForEach-Object { [int]$_.Groups[1].Value } | Sort-Object -Unique) }
foreach ($k in $ko) {
  if ($en -notcontains $k) { continue }
  if (((Get-Places ([string]$texts.ko.$k)) -join ',') -ne ((Get-Places ([string]$texts.en.$k)) -join ',')) { $bad += "$k has other places in ko than in en" }
}
$calls = 0
foreach ($f in $scripts) {
  $tokens = $null; $errors = $null
  $ast = [Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
  $found = $ast.FindAll({ param($a) $a -is [Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'T' }, $true)
  foreach ($c in $found) {
    $el = @($c.CommandElements)
    if ($el.Count -lt 2 -or $el[1] -isnot [Management.Automation.Language.StringConstantExpressionAst]) { continue }
    if (@($el | Where-Object { $_ -is [Management.Automation.Language.VariableExpressionAst] -and $_.Splatted }).Count -gt 0) { continue }
    $key = [string]$el[1].Value; $given = $el.Count - 2
    $calls++
    foreach ($lang in 'ko', 'en') {
      $text = [string]$texts[$lang].$key
      if (-not $text) { continue }                       # told by the check above
      $places = Get-Places $text
      $where = (Rel $f.FullName) + ':' + $c.Extent.StartLineNumber + ' ' + $key + ' (' + $lang + ')'
      if ($given -eq 0) {
        if ($places.Count -gt 0) { $bad += "$where has places but is given no value" }
      } elseif ($places.Count -gt 0 -and $places[$places.Count - 1] -ge $given) {
        $bad += "$where has the place {$($places[$places.Count - 1])} but is given $given"
      } else {
        try { [void]($text -f @(1..$given)) } catch { $bad += "$where cannot be filled in (a single { or })" }
      }
    }
  }
}
Check ("texts have a place for every value the scripts give ($calls)") ($bad.Count -eq 0) (Few $bad)

# ---- 6. the script that goes into the pages parses (when Node.js is there)
$node = Get-Command node -ErrorAction SilentlyContinue
if ($node) {
  $bad = @(); $js = @(Get-ChildItem -LiteralPath (Join-Path $root 'scripts\js') -Filter '*.js' -File)
  foreach ($f in $js) { & $node.Source --check $f.FullName 2>$null | Out-Null; if ($LASTEXITCODE -ne 0) { $bad += (Rel $f.FullName) } }
  Check ("scripts\js parses ($($js.Count))") ($bad.Count -eq 0) ($bad -join ' | ')
} else { Note 'Node.js not found: scripts\js was not parsed' }

# ---- 7. the documents point at files and headings that exist, and say the same in both languages
# The anchors GitHub gives the headings of a document (small letters, signs dropped, "-" for a space, "-1" for
# the second heading of the same name), and the ids written as HTML.
function Get-Anchors([string]$Text) {
  $set = @{}; $fence = $false
  foreach ($line in ($Text -split "`n")) {
    $l = $line.TrimEnd("`r")
    if ($l -match '^\s*(```|~~~)') { $fence = -not $fence; continue }
    if ($fence) { continue }
    foreach ($m in [regex]::Matches($l, '(?i)\s(?:id|name)="([^"]+)"')) { $set[$m.Groups[1].Value.ToLowerInvariant()] = 1 }
    if ($l -notmatch '^ {0,3}#{1,6}\s+(.+?)\s*#*\s*$') { continue }
    $h = $Matches[1]
    $h = [regex]::Replace($h, '!?\[([^\]]*)\]\([^)]*\)', '$1')
    $h = [regex]::Replace($h, '<[^>]+>', '')
    $slug = [regex]::Replace($h.ToLowerInvariant(), '[^\p{L}\p{N}\p{M}\p{Pc} \-]', '').Replace(' ', '-')
    $k = 0; $s = $slug
    while ($set.ContainsKey($s)) { $k++; $s = $slug + '-' + $k }
    $set[$s] = 1
  }
  return $set
}
$bad = @(); $links = 0; $badMark = @(); $marks = 0; $anchors = @{}
$docs = Get-Files '*.md'
foreach ($f in $docs) {
  $text = Read-Text $f.FullName
  $dir = Split-Path -Parent $f.FullName
  foreach ($m in [regex]::Matches($text, '\]\(([^)\s]+)\)')) {
    $t = $m.Groups[1].Value
    if ($t -match '^(?i)(https?:|mailto:)') { continue }
    $part = @($t -split '#', 2)
    $file = $f.FullName
    if ($part[0]) {
      $links++
      $file = Join-Path $dir ([Uri]::UnescapeDataString($part[0]).Replace('/', '\'))
      if (-not (Test-Path -LiteralPath $file)) { $bad += ((Rel $f.FullName) + ' -> ' + $part[0]); continue }
    }
    if ($part.Count -lt 2 -or -not $part[1] -or $file -notmatch '\.md$' -or -not (Test-Path -LiteralPath $file -PathType Leaf)) { continue }
    $marks++
    if (-not $anchors.ContainsKey($file)) { $anchors[$file] = Get-Anchors (Read-Text $file) }
    if (-not $anchors[$file].ContainsKey([Uri]::UnescapeDataString($part[1]).ToLowerInvariant())) { $badMark += ((Rel $f.FullName) + ' -> ' + $t) }
  }
}
Check ("links between the documents lead to files ($links)") ($bad.Count -eq 0) ($bad -join ' | ')
Check ("links to a heading lead to a heading ($marks)") ($badMark.Count -eq 0) (Few $badMark)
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
# addresses of files of this repository on github.com (llms.txt gives them to AI tools): the file is there
$market = (Read-Text (Join-Path $root '.claude-plugin\marketplace.json')) | ConvertFrom-Json
$repo = ''
try { $repo = ([Uri][string]$market.plugins[0].repository).AbsolutePath.Trim('/') } catch {}
$bad = @(); $n = 0
if (-not $repo) { $bad += 'marketplace.json does not name the repository' }
else {
  $rx = 'https://(?:raw\.githubusercontent\.com/' + [regex]::Escape($repo) + '/main|github\.com/' + [regex]::Escape($repo) + '/(?:blob|tree)/main)/([^\s)>"''`\]]+)'
  foreach ($f in @($docs + (Get-Files 'llms.txt'))) {
    foreach ($m in [regex]::Matches((Read-Text $f.FullName), $rx)) {
      $n++
      $t = [Uri]::UnescapeDataString((($m.Groups[1].Value -split '[#?]')[0]).TrimEnd('.', ','))
      if (-not (Test-Path -LiteralPath (Join-Path $root $t.Replace('/', '\')))) { $bad += ((Rel $f.FullName) + ' -> ' + $t) }
    }
  }
}
Check ("addresses of files of this repository lead to files ($n)") ($bad.Count -eq 0) (Few $bad)
# the commands that install the skill: the same lines in the Korean README, the English README and llms.txt,
# with the repository and the names marketplace.json gives
$bad = @(); $sets = @{}
foreach ($name in 'README.md', 'README-EN.md', 'llms.txt') {
  $sets[$name] = @((Read-Text (Join-Path $root $name)) -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^(git clone |/plugin )' } | Sort-Object -Unique)
}
if ($sets['README.md'].Count -eq 0) { $bad += 'README.md has no line that starts with "git clone" or "/plugin"' }
foreach ($name in 'README-EN.md', 'llms.txt') {
  if (($sets[$name] -join "`n") -cne ($sets['README.md'] -join "`n")) { $bad += ($name + ' has other install commands than README.md') }
}
foreach ($line in $sets['README.md']) {
  $ok = $true
  if ($line -match '^git clone ') { $ok = $line.Contains('https://github.com/' + $repo + '.git ') }
  elseif ($line -match '^/plugin marketplace add (\S+)$') { $ok = ($Matches[1] -ceq $repo) }
  elseif ($line -match '^/plugin install (\S+)$') { $ok = ($Matches[1] -ceq ([string]$market.plugins[0].name + '@' + [string]$market.name)) }
  if (-not $ok) { $bad += ('README.md: ' + $line) }
}
Check ("the install commands are the same in both READMEs and llms.txt ($($sets['README.md'].Count))") ($bad.Count -eq 0) (Few $bad)
# the number of automated checks the two READMEs name ("\uXXXX": the Korean words, this file being plain ASCII)
$a = ''; $b = ''
if ((Read-Text (Join-Path $root 'README.md')) -match '\uC790\uB3D9 \uAC80\uC0AC (\d+)\uAC1C') { $a = $Matches[1] }
if ((Read-Text (Join-Path $root 'README-EN.md')) -match '(\d+) automated checks') { $b = $Matches[1] }
if ($a -and $b) { Check ("both READMEs name the same number of automated checks ($a)") ($a -eq $b) "README.md $a / README-EN.md $b" }
else { Note 'the number of automated checks was not found in both READMEs, so it was not compared' }

# ---- 8. one version in three places; one name for the skill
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
# SKILL.md starts with "---", name, description, "---". An agent reads the name and the description to decide
# whether to use the skill: a name of small letters, digits and "-" (64 at most), a description of 1024
# characters at most. A longer one is cut or the skill is not loaded.
$skill = ''; $about = ''; $head = ''
$skillText = Read-Text (Join-Path $root 'SKILL.md')
if ($skillText -match '(?s)\A---\r?\n(.*?)\r?\n---\r?\n') { $head = $Matches[1] }
$inAbout = $false
foreach ($line in ($head -split "`n")) {
  $l = $line.TrimEnd("`r")
  if ($l -match '^name:\s*(.*?)\s*$') { $skill = $Matches[1].Trim('"', "'"); $inAbout = $false }
  elseif ($l -match '^description:\s*(.*?)\s*$') { $about = $Matches[1]; $inAbout = $true; if ($about -match '^[>|][+-]?$') { $about = '' } }
  elseif ($inAbout -and $l -match '^\s+(\S.*?)\s*$') { $about = ($about + ' ' + $Matches[1]).Trim() }
  else { $inAbout = $false }
}
$about = $about.Trim('"', "'")
$plugin = [string]$market.plugins[0].name
Check 'SKILL.md and marketplace.json name the same skill' ($skill -and $skill -eq $plugin) "SKILL.md $skill / marketplace.json $plugin"
Check ("SKILL.md starts with a name and a description an agent can load ($($about.Length) of 1024 characters)") ($skill -cmatch '^[a-z0-9]+(-[a-z0-9]+)*$' -and $skill.Length -le 64 -and $about.Length -ge 1 -and $about.Length -le 1024) "name '$skill', description of $($about.Length) characters"

# ---- 9. the workbooks of the repository carry no account name, no organization and no folder of a PC
#         (Excel writes them on every save; examples\clear-info.ps1 takes them out)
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
      # the organization Office was set up for (Excel of a company PC writes it)
      if ($e.FullName -eq 'docProps/app.xml') {
        foreach ($m in [regex]::Matches($text, '<Company>([^<]*)<')) {
          if ($m.Groups[1].Value.Trim()) { $bad += ((Rel $f.FullName) + ': Company') }
        }
      }
      if ($text -match 'absPath' -or $text -match '(?i)[A-Z]:\\Users\\') { $bad += ((Rel $f.FullName) + ': a folder of a PC in ' + $e.FullName) }
    }
  } finally { $zip.Dispose() }
}
Check ("workbooks carry no account name, no organization and no folder of a PC ($($books.Count))") ($bad.Count -eq 0) (($bad -join ' | ') + '   run examples\clear-info.ps1')

# ---- 9b. the macro project of every workbook names its modules in plain letters. A project without the
#          modules of the workbook and the sheets gets them from Excel, under names in the language of that
#          Excel; Excel for Mac reads such a name wrong and stops with a compile error when the file opens.
$bad = @(); $macroBooks = @(Get-Files '*.xlsm')
try {
  if (-not ('OleKit.VbaProj' -as [type])) { Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $root 'scripts\cs\VbaKit.cs'))) }
  foreach ($f in $macroBooks) {
    $bin = Join-Path ([IO.Path]::GetTempPath()) ('xlhtml-static-' + [Guid]::NewGuid().ToString('N') + '.bin')
    $zip = [IO.Compression.ZipFile]::OpenRead($f.FullName)
    try {
      $e = $zip.GetEntry('xl/vbaProject.bin')
      if (-not $e) { $bad += ((Rel $f.FullName) + ': no macro project'); continue }
      $ms = New-Object IO.MemoryStream; $st = $e.Open(); $st.CopyTo($ms); $st.Dispose()
      [IO.File]::WriteAllBytes($bin, $ms.ToArray())
    } finally { $zip.Dispose() }
    try {
      $project = $null; $names = @()
      foreach ($e in [OleKit.Cfb]::ReadAll($bin)) {
        $names += $e.Path
        if ($e.Path -eq 'PROJECT') { $project = $e.Data }
      }
      foreach ($n in $names) { foreach ($c in $n.ToCharArray()) { if ([int]$c -gt 127) { $bad += ((Rel $f.FullName) + ': a module named outside plain letters'); break } } }
      if (-not $project) { $bad += ((Rel $f.FullName) + ': no PROJECT stream'); continue }
      foreach ($b in $project) { if ($b -gt 127) { $bad += ((Rel $f.FullName) + ': PROJECT has letters outside ASCII'); break } }
      if ([Text.Encoding]::ASCII.GetString($project) -notmatch '(?m)^Document=ThisWorkbook/') { $bad += ((Rel $f.FullName) + ': no module ThisWorkbook') }
    } finally { Remove-Item -LiteralPath $bin -Force -ErrorAction SilentlyContinue }
  }
} catch { $bad += ('could not read: ' + $_.Exception.Message) }
Check ("the macro modules of the workbooks have names in plain letters, for Excel for Mac ($($macroBooks.Count))") ($bad.Count -eq 0) (($bad -join ' | ') + '   build the workbook again (examples\build-examples.ps1)')

[Console]::Out.WriteLine('')
[Console]::Out.WriteLine("$($script:Count) checks, $($script:Fails) failed")
if ($script:Fails -gt 0) { exit 1 }
exit 0
