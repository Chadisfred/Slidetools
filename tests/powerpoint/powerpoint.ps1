# Works the real PowerPoint for run.js, one verb per call, and prints JSON. Every verb touches only
# the scratch deck at $Deck, never another open presentation.
param([string]$Verb, [string]$Deck, [string]$Json = "{}")
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$a = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Json)) | ConvertFrom-Json

if ($Verb -eq "running") { @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count; exit }
if ($Verb -eq "path") { (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\powerpnt.exe")."(default)" | ConvertTo-Json; exit }

if ($Verb -eq "panel") {
  # Clicks Slide Tools Panel on the Home tab, as a person would
  Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
  $AE = [Windows.Automation.AutomationElement]
  $ids = @(Get-Process POWERPNT).Id
  $byName = New-Object Windows.Automation.PropertyCondition($AE::NameProperty, "Slide Tools Panel")
  foreach ($w in $AE::RootElement.FindAll("Children", [Windows.Automation.Condition]::TrueCondition)) {
    if ($ids -notcontains $w.Current.ProcessId) { continue }
    foreach ($b in $w.FindAll("Descendants", $byName)) {
      $p = $null
      if ($b.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$p)) { $p.Invoke(); "true"; exit }
      if ($b.TryGetCurrentPattern([Windows.Automation.TogglePattern]::Pattern, [ref]$p)) { $p.Toggle(); "true"; exit }
    }
  }
  "false"; exit
}

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
$pres = @($app.Presentations | Where-Object { $_.FullName -eq $Deck })[0]
if (-not $pres) { throw "The scratch deck is not open" }
function Hex($rgb) { "#{0:X2}{1:X2}{2:X2}" -f ($rgb -band 255), (($rgb -shr 8) -band 255), (($rgb -shr 16) -band 255) }
function Rgb($hex) { $n = [Convert]::ToInt32($hex.TrimStart("#"), 16); (($n -band 255) -shl 16) -bor ($n -band 0xFF00) -bor ($n -shr 16) }
function Current { $pres.Windows.Item(1).View.Slide }

switch ($Verb) {
  "ready" { "true" }
  "slide" { # a new blank slide at the end, shown in the window
    $s = $pres.Slides.Add($pres.Slides.Count + 1, 12)
    $pres.Windows.Item(1).Activate(); $pres.Windows.Item(1).View.GotoSlide($s.SlideIndex)
    $s.SlideIndex
  }
  "rect" {
    $s = (Current).Shapes.AddShape(1, $a.left, $a.top, $a.width, $a.height)
    $s.Name = $a.name; $s.Rotation = [single]$a.rotation
    $s.Fill.ForeColor.RGB = Rgb $a.fill
    if ($a.line) { $s.Line.ForeColor.RGB = Rgb $a.line; $s.Line.Weight = $a.weight } else { $s.Line.Visible = 0 }
    if ($a.text) { $s.TextFrame.TextRange.Text = $a.text }
    "true"
  }
  "picture" { $s = (Current).Shapes.AddPicture($a.file, 0, -1, $a.left, $a.top, $a.width, $a.height); $s.Name = $a.name; "true" }
  "select" { (Current).Shapes.Range([string[]]$a.names).Select(); "true" }
  "shapes" {
    $out = foreach ($s in (Current).Shapes) {
      $o = [ordered]@{ name = $s.Name; type = $s.Type; left = $s.Left; top = $s.Top; width = $s.Width; height = $s.Height; rotation = $s.Rotation }
      if ($s.Type -ne 6) {
        $o.fill = $(if ($s.Fill.Visible) { Hex $s.Fill.ForeColor.RGB }); $o.line = $(if ($s.Line.Visible) { Hex $s.Line.ForeColor.RGB })
        if ($s.HasTextFrame) { $f = $s.TextFrame; $o.margins = @($f.MarginLeft, $f.MarginRight, $f.MarginTop, $f.MarginBottom); $o.text = $f.TextRange.Text }
      } else { $o.texts = @($s.GroupItems | Where-Object { $_.HasTextFrame } | ForEach-Object { $_.TextFrame.TextRange.Text }) }
      [pscustomobject]$o
    }
    ConvertTo-Json @($out) -Depth 4 -Compress
  }
  "effects" { # trigger: 1 on click, 2 with the one before, 3 after it
    $out = foreach ($e in (Current).TimeLine.MainSequence) { [pscustomobject]@{ name = $e.Shape.Name; trigger = $e.Timing.TriggerType } }
    ConvertTo-Json @($out) -Compress
  }
  "undo" { $pres.Windows.Item(1).Activate(); $app.CommandBars.ExecuteMso("Undo"); Start-Sleep -Milliseconds 800; "true" }
  "export" { (Current).Export($a.file, "PNG", 1280, 720); "true" }
  "save" { $pres.SaveCopyAs($a.file); "true" }
  "close" { $pres.Saved = -1; $pres.Close(); if ($app.Presentations.Count -eq 0) { $app.Quit() }; "true" }
}
