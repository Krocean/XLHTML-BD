<#
.SYNOPSIS
  Experiment, not part of the tool: makes block-test.xlsx, a workbook without macros whose sheet carries a page
  as a Microsoft 365 interactive content block (the kind PowerPoint runs on a Mac), to find out whether Excel
  runs such a block and whether the page inside can reach the cells. See README.md of this folder.

  -Check   opens the result in the hidden Excel of this PC and tells what Excel made of it (-Shot: a picture).
#>
# Plain ASCII on purpose (see scripts\lib\xl_core.ps1).
param(
  [string]$Html = '',
  [string]$Out = '',
  [string]$Title = 'Still picture: the block is not running here',
  [switch]$Check,
  [string]$Shot = '',
  [int]$WaitSec = 12
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
. (Join-Path $root 'scripts\lib\xl_core.ps1')
Initialize-Console
if (-not $Html) { $Html = Join-Path $PSScriptRoot 'probe.html' }
if (-not $Out) { $Out = Join-Path $PSScriptRoot 'block-test.xlsx' }

$XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
$A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
$MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
$WE = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11'
$WEB_REL = 'http://schemas.microsoft.com/office/2011/relationships/webextension'
$WEB_TYPE = 'application/vnd.ms-office.webextension+xml'
# the interactive content block of Microsoft 365, as PowerPoint files carry it (PPHTML-BD, native_slides.py)
$CATALOG_ID = 'fa000000210'

# a text as JSON text in plain ASCII
function ConvertTo-JsonAscii([string]$s) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('"')
  foreach ($ch in $s.ToCharArray()) {
    $c = [int]$ch
    if ($c -eq 34) { [void]$sb.Append('\"') }
    elseif ($c -eq 92) { [void]$sb.Append('\\') }
    elseif ($c -eq 10) { [void]$sb.Append('\n') }
    elseif ($c -eq 13) { [void]$sb.Append('\r') }
    elseif ($c -eq 9) { [void]$sb.Append('\t') }
    elseif ($c -ge 32 -and $c -lt 127) { [void]$sb.Append($ch) }
    else { [void]$sb.Append('\u' + $c.ToString('x4')) }
  }
  [void]$sb.Append('"')
  return $sb.ToString()
}
function Read-Entry($zip, [string]$name) {
  $e = $zip.GetEntry($name); if (-not $e) { return $null }
  $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); $t = $sr.ReadToEnd(); $sr.Dispose(); return $t
}
function Write-Entry($zip, [string]$name, [string]$text) {
  $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
  $e = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
  $s = $e.Open(); $b = (New-Object Text.UTF8Encoding($false)).GetBytes($text); $s.Write($b, 0, $b.Length); $s.Dispose()
}

# ---- 1. a small workbook with a picture where the page goes (made by the hidden Excel) ---------------------
$work = New-XlWorkDir 'block'
$png = Join-Path $work 'still.png'
New-XlPlaceholderPng $png 1280 720 $Title
$base = Join-Path $work 'base.xlsx'
$app = Start-Xl
Start-XlWatch
try {
  $wb = $app.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  # the values are written where they are named (never inside a function that was handed the cells)
  $ws.Range('A1').Formula = 'item'; $ws.Range('B1').Formula = 'value'
  $ws.Range('A2').Formula = 'price'; $ws.Range('B2').Formula = '1200'
  $ws.Range('A3').Formula = 'count'; $ws.Range('B3').Formula = '3'
  $ws.Range('A4').Formula = 'total'; $ws.Range('B4').Formula = '=B2*B3'
  $ws.Range('A6').Formula = 'written by the block'
  $ws.Columns.Item(1).ColumnWidth = 20; $ws.Columns.Item(2).ColumnWidth = 22
  $left = [single]$ws.Range('D2').Left; $top = [single]$ws.Range('D2').Top
  $pic = $ws.Shapes.AddPicture($png, 0, -1, $left, $top, 640, 360)
  $pic.Name = 'htmlArea1'
  $wb.SaveAs($base, 51)
  $wb.Close($false)
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}

# ---- 2. the block goes in the place of the picture (the picture stays as what shows when the block does not run)
[IO.File]::Copy($base, $Out, $true)
$page = [IO.File]::ReadAllText($Html, [Text.Encoding]::UTF8)
$fs = [IO.File]::Open($Out, 'Open', 'ReadWrite')
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
try {
  $names = @($zip.Entries | ForEach-Object { $_.FullName })
  $drawing = $null; $doc = $null
  foreach ($n in $names) {
    if ($n -match '^xl/drawings/drawing\d+\.xml$') {
      $t = Read-Entry $zip $n
      if ($t -match 'name="htmlArea1"') { $drawing = $n; $doc = New-Object Xml.XmlDocument; $doc.PreserveWhitespace = $true; $doc.LoadXml($t) }
    }
  }
  if (-not $drawing) { throw 'no drawing holds htmlArea1' }
  $ns = New-Object Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace('xdr', $XDR); $ns.AddNamespace('a', $A); $ns.AddNamespace('r', $R)
  $anchor = $doc.SelectSingleNode("/xdr:wsDr/*[.//xdr:cNvPr[@name='htmlArea1']]", $ns)
  $from = $anchor.SelectSingleNode('xdr:from', $ns); $to = $anchor.SelectSingleNode('xdr:to', $ns)
  if (-not $from -or -not $to) { throw 'the picture is not held by a two-cell anchor' }
  $imgRid = $anchor.SelectSingleNode('.//a:blip', $ns).GetAttribute('embed', $R)
  $relName = ($drawing -replace '^xl/drawings/', 'xl/drawings/_rels/') + '.rels'
  $rels = New-Object Xml.XmlDocument; $rels.LoadXml((Read-Entry $zip $relName))
  $rns = New-Object Xml.XmlNamespaceManager($rels.NameTable); $rns.AddNamespace('p', $PR)
  $imgTarget = [string]$rels.SelectSingleNode("/p:Relationships/p:Relationship[@Id='$imgRid']", $rns).GetAttribute('Target')

  # the web extension part: the catalog entry of the block, the page as its property, the picture as its snapshot
  $webPart = 'xl/webextensions/webextension1.xml'
  $wx = New-Object Xml.XmlDocument
  $wx.LoadXml('<we:webextension xmlns:we="' + $WE + '" xmlns:r="' + $R + '"/>')
  $el = $wx.DocumentElement
  $el.SetAttribute('id', '{' + [Guid]::NewGuid().ToString().ToUpperInvariant() + '}')
  $ref = $wx.CreateElement('we', 'reference', $WE)
  $ref.SetAttribute('id', $CATALOG_ID); $ref.SetAttribute('version', '1.0.0.0'); $ref.SetAttribute('store', 'en-US'); $ref.SetAttribute('storeType', 'sdxcatalog')
  [void]$el.AppendChild($ref)
  [void]$el.AppendChild($wx.CreateElement('we', 'alternateReferences', $WE))
  $props = $wx.CreateElement('we', 'properties', $WE)
  $prop = $wx.CreateElement('we', 'property', $WE)
  $prop.SetAttribute('name', 'contentBlockHtml'); $prop.SetAttribute('value', (ConvertTo-JsonAscii $page))
  [void]$props.AppendChild($prop); [void]$el.AppendChild($props)
  [void]$el.AppendChild($wx.CreateElement('we', 'bindings', $WE))
  $snap = $wx.CreateElement('we', 'snapshot', $WE)
  [void]$snap.SetAttribute('embed', $R, 'rId1')
  [void]$el.AppendChild($snap)
  Write-Entry $zip $webPart ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $wx.DocumentElement.OuterXml)
  Write-Entry $zip 'xl/webextensions/_rels/webextension1.xml.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $PR + '"><Relationship Id="rId1" Type="' + $R + '/image" Target="' + $imgTarget + '"/></Relationships>')

  # the drawing points at it
  $i = 1; while ($rels.SelectSingleNode("/p:Relationships/p:Relationship[@Id='rId$i']", $rns)) { $i++ }
  $webRid = "rId$i"
  $nr = $rels.CreateElement('Relationship', $PR)
  $nr.SetAttribute('Id', $webRid); $nr.SetAttribute('Type', $WEB_REL); $nr.SetAttribute('Target', '../webextensions/webextension1.xml')
  [void]$rels.DocumentElement.AppendChild($nr)
  Write-Entry $zip $relName $rels.OuterXml

  # the anchor of the picture now holds the block; a program that does not know blocks takes the picture
  $id = $anchor.SelectSingleNode('.//xdr:cNvPr', $ns).GetAttribute('id')
  $frag = '<xdr:twoCellAnchor xmlns:xdr="' + $XDR + '" xmlns:a="' + $A + '" xmlns:r="' + $R + '" editAs="oneCell">' + $from.OuterXml + $to.OuterXml +
    '<mc:AlternateContent xmlns:mc="' + $MC + '"><mc:Choice xmlns:we="' + $WE + '" Requires="we"><xdr:graphicFrame macro="">' +
    '<xdr:nvGraphicFramePr><xdr:cNvPr id="' + $id + '" name="htmlBlock1" title="HTML"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>' +
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    '<a:graphic><a:graphicData uri="' + $WE + '"><we:webextensionref r:id="' + $webRid + '"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>' +
    '<mc:Fallback><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $id + '" name="htmlBlock1" title="HTML"/><xdr:cNvPicPr><a:picLocks noGrp="1" noRot="1" noChangeAspect="1" noMove="1" noResize="1" noEditPoints="1" noAdjustHandles="1" noChangeArrowheads="1" noChangeShapeType="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
    '<xdr:blipFill><a:blip r:embed="' + $imgRid + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></mc:Fallback>' +
    '</mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>'
  $tmp = New-Object Xml.XmlDocument; $tmp.LoadXml($frag)
  [void]$doc.DocumentElement.ReplaceChild($doc.ImportNode($tmp.DocumentElement, $true), $anchor)
  Write-Entry $zip $drawing $doc.OuterXml
  $ct = Read-Entry $zip '[Content_Types].xml'
  if ($ct -notmatch [regex]::Escape("/$webPart")) {
    $ct = $ct -replace '</Types>', ('<Override PartName="/' + $webPart + '" ContentType="' + $WEB_TYPE + '"/></Types>')
    Write-Entry $zip '[Content_Types].xml' $ct
  }
} finally { $zip.Dispose(); $fs.Dispose() }
Say ("made: $Out (" + (Get-Item -LiteralPath $Out).Length + ' bytes, the page has ' + $page.Length + ' characters)')
if (-not $Check) { exit 0 }

# ---- 3. what the Excel of this PC makes of it (the hidden one) -------------------------------------------------
$app = Start-Xl
Start-XlWatch
try {
  # the questions Excel asks are written down (and closed) by the watch
  $app.DisplayAlerts = $true
  Say ('Excel ' + $app.Version + ' build ' + $app.Build)
  $wb = $null
  try { $wb = $app.Workbooks.Open($Out, 0, $true) } catch { Say ('Excel did not open the file: ' + $_.Exception.Message) }
  $asked = @(Get-XlDialogs)
  if ($asked.Count -gt 0) { Say ('Excel asked: ' + ($asked -join ' / ')) } else { Say 'Excel opened the file without a question (it did not call the file damaged)' }
  if ($wb) {
    try { $app.WindowState = -4137 } catch {}
    $ws = $wb.ActiveSheet
    foreach ($s in $ws.Shapes) {
      $kind = [string]$s.Type; if ($s.Type -eq 27) { $kind = '27 = a web add-in (the block)' } elseif ($s.Type -eq 13) { $kind = '13 = a plain picture' }
      Say ('shape: ' + $s.Name + ', type ' + $kind + ', at ' + $s.TopLeftCell.Address($false, $false) + ', ' + [int]$s.Width + ' x ' + [int]$s.Height + ' pt')
    }
    Start-Sleep -Seconds $WaitSec
    $later = @(Get-XlDialogs)
    if ($later.Count -gt $asked.Count) { Say ('Excel asked later: ' + ($later -join ' / ')) }
    if ($Shot) {
      try { [void][DeskKit.Desk]::Capture($script:XlDesk, [IntPtr][int64]$wb.Windows.Item(1).Hwnd, $Shot, 2); Say "picture of the window: $Shot" } catch { Say ('no picture: ' + $_.Exception.Message) }
    }
    $wb.Saved = $true; $wb.Close($false)
  }
} finally {
  Stop-XlWatch
  try { [void](Stop-Xl) } catch {}
}
