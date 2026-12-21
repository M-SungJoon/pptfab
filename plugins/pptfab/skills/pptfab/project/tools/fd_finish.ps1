# Finish step: place icons, embed the fonts, export slide PNGs and PDF through PowerPoint (COM).
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File tools\fd_finish.ps1 <deck.pptx>
# Reads <deck.pptx>.icons.json written by the builder: [slide, icon, x_px, y_px, size_px, on_dark | "cream"].
param([Parameter(Mandatory=$true)][string]$Pptx)
$Pptx  = (Resolve-Path $Pptx).Path
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path
$icons = Join-Path (Split-Path -Parent $tools) "assets\Icons"
$ink   = Join-Path $tools "icons-ink"
$slots = @()
if (Test-Path "$Pptx.icons.json") { $slots = Get-Content "$Pptx.icons.json" -Raw | ConvertFrom-Json }
$pal = @{deep='004445'; cream='FAF5E4'; onacc='10231F'}            # colour theme of the deck (fd_presets via the builder)
if (Test-Path "$Pptx.palette.json") { $j = Get-Content "$Pptx.palette.json" -Raw | ConvertFrom-Json; $pal = @{deep=$j.deep; cream=$j.cream; onacc=$j.onacc} }
$wasOpen = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0   # never close a PowerPoint the user has open
$pp = New-Object -ComObject PowerPoint.Application
$p = $pp.Presentations.Open($Pptx,$false,$false,$false)
foreach($s in $slots){
  $svg = Join-Path $icons "$($s[1]).svg"
  if(($s[5] -is [string]) -and ($s[5] -eq 'cream')){ $from='#004445'; $to="#$($pal.cream)" }   # cream icon on a deep tone box - subtitle mark
  elseif($s[5]){                                                   # ink icon on an accent circle
    $inkSvg = Join-Path $ink "$($s[1])-ink.svg"
    if(Test-Path $inkSvg){ $svg = $inkSvg; $from='#10231F' } else { $from='#004445' }   # no ink file: recolour the base icon
    $to="#$($pal.onacc)" }
  else { $from='#004445'; $to="#$($pal.deep)" }
  if($from -ne $to){
    $tmp = Join-Path $env:TEMP "fd-icon-$($s[1])-$($to.TrimStart('#')).svg"
    [IO.File]::WriteAllText($tmp, ([IO.File]::ReadAllText($svg) -replace "stroke=`"$from`"", "stroke=`"$to`""))
    $svg = $tmp
  }
  $pic = $p.Slides.Item([int]$s[0]).Shapes.AddPicture($svg,0,-1,[double]$s[2]*0.75,[double]$s[3]*0.75,[double]$s[4]*0.75,[double]$s[4]*0.75)
  $pic.Name = "icon-$($s[1])"
}
# client CI: every empty "Logo slot" frame gets the light CI, every "Logo slot (dark)" the reverse CI, fitted
$logos = 0
# slot names: "Logo slot" (light ground) / "Logo slot (dark)" (dark ground); a " · left" suffix aligns the CI left
function Place-Logo($shapes, $slotName, $file){
  for($i=$shapes.Count;$i -ge 1;$i--){
    $f = $shapes.Item($i)
    if(($f.Name -ne $slotName) -and ($f.Name -ne "$slotName · left")){ continue }
    if($f.HasTextFrame -and $f.TextFrame.HasText){ continue }   # the 'CI·Logo' text placeholder is not a slot
    $l = $shapes.AddPicture($file,0,-1,$f.Left,$f.Top,-1,-1)
    $l.LockAspectRatio = -1
    $l.Height = 21                                         # 28px
    if($l.Width -gt $f.Width){ $l.Width = $f.Width }
    if($f.Name -like '* left'){ $l.Left = $f.Left } else { $l.Left = $f.Left + $f.Width - $l.Width }
    $l.Top = $f.Top + ($f.Height - $l.Height)/2
    $l.Name = "Client CI"; $f.Delete(); $script:logos++
  }
}
function Place-Everywhere($slotName, $file){              # masters, their layouts, and slides
  foreach($d in $p.Designs){
    Place-Logo $d.SlideMaster.Shapes $slotName $file
    foreach($cl in $d.SlideMaster.CustomLayouts){ Place-Logo $cl.Shapes $slotName $file }
  }
  foreach($sl in $p.Slides){ Place-Logo $sl.Shapes $slotName $file }
}
if (Test-Path "$Pptx.logo.json") {
  $lg = Get-Content "$Pptx.logo.json" -Raw | ConvertFrom-Json
  if($lg.light){ Place-Everywhere "Logo slot" $lg.light }
  if($lg.dark){ Place-Everywhere "Logo slot (dark)" $lg.dark }
}
# save with the used fonts embedded (subset): a PC without them otherwise falls back to another font,
# lines grow and titles wrap (example/04). Then list any font that still did not go in.
$p.SaveAs($Pptx, 24, -1)
$used = @(); for($i=1;$i -le $p.Fonts.Count;$i++){ $f=$p.Fonts.Item($i); if($f.Embeddable){ $used += $f.Name } }
$png = [IO.Path]::ChangeExtension($Pptx, $null).TrimEnd('.') + "-png"
New-Item -ItemType Directory -Force $png | Out-Null
for($k=1;$k -le $p.Slides.Count;$k++){ $p.Slides.Item($k).Export("$png\s$k.png","PNG",1280,720) }
$p.SaveAs([IO.Path]::ChangeExtension($Pptx, ".pdf"),32)
$p.Close(); if (-not $wasOpen) { $pp.Quit() }
# check the saved file itself (the Fonts.Embedded flag is not refreshed by SaveAs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($Pptx)
$xml = (New-Object IO.StreamReader(($z.Entries | Where-Object FullName -eq "ppt/presentation.xml").Open())).ReadToEnd(); $z.Dispose()
$emb = [regex]::Matches(($xml -replace '(?s).*<p:embeddedFontLst>|</p:embeddedFontLst>.*',''), 'typeface="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
if($xml -notmatch '<p:embeddedFontLst>'){ $emb = @() }
$missing = @($used | Where-Object { $emb -notcontains $_ })
if (Test-Path "$Pptx.icons.json") { Remove-Item "$Pptx.icons.json" }
if (Test-Path "$Pptx.logo.json") { Remove-Item "$Pptx.logo.json" }
if (Test-Path "$Pptx.palette.json") { Remove-Item "$Pptx.palette.json" }
"done: $($slots.Count) icons, $logos logos, fonts embedded" + $(if($missing.Count){" (NOT embedded: " + ($missing -join ", ") + ")"}else{""}) + ", PNGs in $png, PDF saved"
