# capture_all.ps1: real Excel pictures of the workbooks for the interactive guide. RUN BY HAND. About ten minutes.
#
#   powershell -NoProfile -File capture_all.ps1          (reads the build in <repo>\out)
#   powershell -NoProfile -File capture_all.ps1 -Src "D:\somewhere\out"
#
# A policy that runs local scripts, such as RemoteSigned, is enough; no execution-policy bypass is needed.
#
# What it does: copies the built sample and blank workbooks from -Src into .\xl_all\, opens the COPIES in Excel,
# walks them through every state the guide shows (a day's work, paging, the Key Dates and Growth pages, time, setup,
# a year end with its wrong paste, a version move, a text update), and saves one numbered PNG per
# state plus geometry.json and log.txt. It never touches the source folders.
# Then rebuild the guide (python make_interactive.py ...): each panel uses the real capture when it exists.
#
# How it stays safe:
#   - Pictures are taken with the PrintWindow API only: Excel draws its own window into a bitmap, so no other
#     window can ever be captured. The screen is never copied.
#   - DisplayAlerts is switched off before every operation that could raise a dialog, links are never updated,
#     and a watchdog process closes this Excel instance if the script has not finished in $TimeoutMinutes.
#   - Every capture and every stage is wrapped: one failure is logged and the rest still run.
#   - Cell values are written through InvokeMember("Value2", SetProperty): a plain Value2 assignment fails with a
#     cast error after an earlier assignment of another type. No function here is named Move or NV: PowerShell
#     aliases shadow those names.
# The list of captures and the cell ranges measured on each come from capture_spec.json, which
# make_interactive.py writes; the two cannot drift apart. Every capture name starts s5-.
param(
  [string]$Out = (Join-Path $PSScriptRoot "xl_all"),
  [string]$Src = (Join-Path $PSScriptRoot "..\..\out"),
  [string]$Only = "",                  # optional: capture names, comma between them, to retake; the other pictures stay (log_only.txt)
  [int]$WidthPx = 1200, [int]$HeightPx = 960,
  [int]$TimeoutMinutes = 40
)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class PmW {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  public struct RECT { public int L, T, R, B; } }
"@
[void][PmW]::SetProcessDPIAware()

New-Item -ItemType Directory -Force -Path $Out | Out-Null
$want = @($Only.Split(",") | Where-Object { $_ -ne "" })
$log = Join-Path $Out $(if ($Only) { "log_only.txt" } else { "log.txt" }); Set-Content -Path $log -Value "" -Encoding utf8
if (-not $Only) { Get-ChildItem $Out -Filter "*.png" | Remove-Item -Force }
if (-not $Only -and (Test-Path (Join-Path $Out "geometry.json"))) { Remove-Item (Join-Path $Out "geometry.json") -Force }
# Say writes to the log and the console only. It must not write to the pipeline: a function that calls it and returns a value
# (FillOutbox) would otherwise return the logged lines with its value.
function Say($t) { Add-Content -Path $log -Value $t -Encoding utf8; Write-Host $t }

$specPath = Join-Path $PSScriptRoot "capture_spec.json"
if (-not (Test-Path $specPath)) { Say "capture_spec.json is missing: run make_interactive.py once first."; exit 1 }
$spec = Get-Content $specPath -Raw -Encoding utf8 | ConvertFrom-Json
$sample = Join-Path $Src "Practice_Management_OS_Sample.xlsx"; $clean = Join-Path $Src "Practice_Management_OS.xlsx"
if (-not (Test-Path $sample) -or -not (Test-Path $clean)) { Say "Built workbooks not found in $Src"; exit 1 }

$script:n = 0; $script:scale = 1.0; $geo = @{}; $xl = $null; $watch = $null
if ($Only) { (Get-Content (Join-Path $Out "geometry.json") -Raw -Encoding utf8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $geo[$_.Name] = $_.Value } }
$HOME_PAGE = 15000                       # a pager's linked cell rests here; one less is the next page, or the next tile
function Quiet { if ($null -ne $xl) { $xl.DisplayAlerts = $false } }
function D($y, $m, $d) { [double](Get-Date -Year $y -Month $m -Day $d).Date.ToOADate() }
function SetV($rng, $v) { [void]$rng.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $rng, @($v)) }
function OpenCopy([string]$from, [string]$name) {
  $p = Join-Path $Out $name; Copy-Item $from $p -Force; Quiet
  return $xl.Workbooks.Open($p, 0, $false)          # UpdateLinks = 0: never prompts about links
}
function Unlock($ws) { try { $ws.Unprotect() } catch { } }
function NameCell($wb, [string]$n) { return ,($wb.Names.Item($n).RefersToRange) }   # the comma stops PowerShell unrolling a multi-cell range into its cells
function NameText($wb, [string]$n) { try { return [string]$wb.Names.Item($n).RefersToRange.Text } catch { return "(no name $n)" } }
function Cols($ws) { $m = @{}; for ($c = 1; $c -le 60; $c++) { $t = [string]$ws.Cells.Item(1, $c).Text; if ($t -ne "") { $m[$t] = $c } }; return $m }
function NextRow($wb, [string]$sheet) {
  $st = $wb.Worksheets.Item("Settings")
  for ($r = 3; $r -le 14; $r++) { if ([string]$st.Cells.Item($r, 5).Text -eq $sheet) { return [int]$st.Cells.Item($r, 8).Value2 } }
  throw "NextRow not found for $sheet"
}
# write one row the way Copilot does: input cells only, plus RowNo; IDs appear by formula
function PutRow($wb, [string]$sheet, [int]$row, [hashtable]$vals) {
  $ws = $wb.Worksheets.Item($sheet); Unlock $ws; $c = Cols $ws
  foreach ($k in $vals.Keys) {   # a column this build lacks is skipped
    if ($c.ContainsKey($k)) { $val = $vals[$k]; if ($val -is [psobject]) { $val = $val.psobject.BaseObject }
      if ($val -is [datetime]) { $val = [double]$val.ToOADate() } elseif ($val -is [ValueType] -and $val -isnot [bool]) { $val = [double]$val } elseif ($null -ne $val -and $val -isnot [bool]) { $val = [string]$val }
      $cell = $ws.Cells.Item($row, [int]$c[$k])
      try { SetV $cell $val } catch { Say ("      could not write " + $sheet + "." + $k + " = " + $val + " : " + $_.Exception.Message) } }
  }
  if ($c.ContainsKey("RowNo")) { SetV $ws.Cells.Item($row, [int]$c["RowNo"]) ([double]$row) }
}
# a setting by its name in column A of the Settings sheet
function PutSetting($wb, [string]$name, $val) {
  $st = $wb.Worksheets.Item("Settings"); Unlock $st
  for ($r = 3; $r -le 60; $r++) { if ([string]$st.Cells.Item($r, 1).Text -eq $name) { SetV $st.Cells.Item($r, 2) $val; return } }
  Say "      setting not found: $name"
}
# the linked cell of a pager on the Today page: found by the words of its panel, so a moved row cannot break it
function PagerCell($wb, [string]$starts, [int]$down) {
  $ws = $wb.Worksheets.Item("Today")
  for ($r = 18; $r -le 80; $r++) { if (([string]$ws.Cells.Item($r, 2).Text).StartsWith($starts)) { return ,($ws.Cells.Item($r + $down, 13)) } }
  throw "pager not found: $starts"
}
function PaneXY($w, $cell, [bool]$far) {
  for ($i = 1; $i -le $w.Panes.Count; $i++) {
    $p = $w.Panes.Item($i); $v = $p.VisibleRange
    if ($cell.Row -ge $v.Row -and $cell.Row -lt ($v.Row + $v.Rows.Count) -and $cell.Column -ge $v.Column -and $cell.Column -lt ($v.Column + $v.Columns.Count)) {
      $x = [double]$cell.Left; $y = [double]$cell.Top
      if ($far) { $x += [double]$cell.Width; $y += [double]$cell.Height }
      return @([double]$p.PointsToScreenPixelsX($x), [double]$p.PointsToScreenPixelsY($y))
    }
  }
  return $null
}
# one capture: show the sheet as capture_spec.json says, let Excel draw itself into a bitmap, measure the ranges
function Cap($wb, [string]$name, [string]$select = "") {
  try {
    $s = $spec.$name
    if ($null -eq $s) { Say "SKIP  $name : not in capture_spec.json"; return }
    if ($Only -and $want -notcontains $name) { return }
    Quiet
    $ws = $null; try { $ws = $wb.Worksheets.Item([string]$s.sheet) } catch { }
    if ($null -eq $ws) { Say "SKIP  $name : this workbook has no sheet named $($s.sheet)"; return }
    $wb.Activate(); $ws.Activate()
    if ($s.hide) { Unlock $ws; $ws.Range([string]$s.hide).EntireRow.Hidden = $true }
    $w = $xl.ActiveWindow; $w.Zoom = [int]$s.zoom
    $top = $ws.Range([string]$s.top)
    if ($select -ne "-") {
      $w.ScrollRow = $top.Row; $w.ScrollColumn = $top.Column
      if ($select -ne "") { try { $ws.Range([string]$select).Select() | Out-Null } catch { Say "      $name : could not select $select; the picture is taken without the selection"; $top.Select() | Out-Null } } else { $top.Select() | Out-Null }
      $w.ScrollRow = $top.Row; $w.ScrollColumn = $top.Column
    }
    $xl.ScreenUpdating = $true; Start-Sleep -Milliseconds 900
    $h = [IntPtr]$xl.Hwnd; $r = New-Object PmW+RECT; [void][PmW]::GetWindowRect($h, [ref]$r)
    $wpx = $r.R - $r.L; $hpx = $r.B - $r.T
    $bmp = New-Object System.Drawing.Bitmap $wpx, $hpx
    $g = [System.Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc()
    [void][PmW]::PrintWindow($h, $hdc, 2)            # 2 = PW_RENDERFULLCONTENT: the window paints itself; nothing else can appear
    $g.ReleaseHdc($hdc); $g.Dispose()
    $script:n++; $file = if ($Only) { $geo[$name].file } else { "{0:d2}-{1}.png" -f $script:n, $name }
    $bmp.Save((Join-Path $Out $file), [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    # geometry: where each cell range the guide points at sits in the picture, as fractions of its width and height
    $ranges = @{}; $ok = $true
    try {
      $a = PaneXY $w $top $false; $b = PaneXY $w $top $true
      if ($null -ne $a -and $null -ne $b -and [double]$top.Width -gt 0) {
        $expect = [double]$top.Width * ([double]$w.Zoom / 100.0) * $script:scale
        if ($expect -gt 4 -and [math]::Abs((($b[0] - $a[0]) / $expect) - 1.0) -gt 0.15) { $ok = $false; Say "      geometry check failed for $name (cell width $([int]($b[0]-$a[0])) px, expected $([int]$expect)); ranges left out" }
      }
      if ($ok) {
        foreach ($addr in @($s.ranges)) {
          if (-not $addr) { continue }
          $rg = $ws.Range([string]$addr)
          # A range that runs off the window is measured where it shows; only a range with no cell on screen is left out.
          # The visible part is worked out by row and column numbers in each pane (frozen panes make several), and the
          # parts are joined. Application.Intersect is not used: PowerShell cannot call it through COM with two arguments.
          $ra = [int]$rg.Row; $rb = $ra + [int]$rg.Rows.Count - 1; $ca = [int]$rg.Column; $cb = $ca + [int]$rg.Columns.Count - 1
          $box = $null
          for ($i = 1; $i -le $w.Panes.Count; $i++) {
            $pn = $w.Panes.Item($i); $v = $pn.VisibleRange
            $va = [int]$v.Row; $vb = $va + [int]$v.Rows.Count - 1; $vc = [int]$v.Column; $vd = $vc + [int]$v.Columns.Count - 1
            $r1 = [math]::Max($ra, $va); $r2 = [math]::Min($rb, $vb); $c1 = [math]::Max($ca, $vc); $c2 = [math]::Min($cb, $vd)
            if ($r1 -gt $r2 -or $c1 -gt $c2) { continue }
            $a1 = $ws.Cells.Item($r1, $c1); $a2 = $ws.Cells.Item($r2, $c2)
            $x0 = [double]$pn.PointsToScreenPixelsX([double]$a1.Left); $y0 = [double]$pn.PointsToScreenPixelsY([double]$a1.Top)
            $x1 = [double]$pn.PointsToScreenPixelsX([double]$a2.Left + [double]$a2.Width); $y1 = [double]$pn.PointsToScreenPixelsY([double]$a2.Top + [double]$a2.Height)
            if ($null -eq $box) { $box = @($x0, $y0, $x1, $y1) }
            else { $box = @([math]::Min($box[0], $x0), [math]::Min($box[1], $y0), [math]::Max($box[2], $x1), [math]::Max($box[3], $y1)) }
          }
          if ($null -eq $box) { Say "      $name : $addr is not on screen"; continue }
          $q = @((($box[0] - $r.L) / $wpx), (($box[1] - $r.T) / $hpx), (($box[2] - $r.L) / $wpx), (($box[3] - $r.T) / $hpx))
          for ($k = 0; $k -lt 4; $k++) { $q[$k] = [math]::Round([math]::Max(0.0, [math]::Min(1.0, [double]$q[$k])), 4) }
          if ($q[2] - $q[0] -lt 0.002 -or $q[3] - $q[1] -lt 0.002) { Say "      $name : $addr is not on screen"; continue }
          $ranges[[string]$addr] = $q
        }
      }
    } catch { Say "      geometry failed for $name : $($_.Exception.Message)" }
    $geo[$name] = @{ file = $file; w = $wpx; h = $hpx; zoom = [int]$w.Zoom; ranges = $ranges }
    Say ("shot  {0}  ({1} ranges)" -f $file, $ranges.Count)
  } catch { Say "FAIL  $name : $($_.Exception.Message) @ line $($_.InvocationInfo.ScriptLineNumber)" }
}
function Stage([string]$title, [scriptblock]$body) {
  if ($Only -and $script:n -ge $want.Count) { return }      # everything asked for is taken
  Say ""; Say "=== $title"
  try { & $body } catch { Say "STAGE FAILED: $title : $($_.Exception.Message) @ line $($_.InvocationInfo.ScriptLineNumber)" }
}
function RolloverSays($wb, [string]$label) {
  try { $xl.CalculateFull(); Say ("      {0}: bar = {1} | import = {2}" -f $label, $wb.Worksheets.Item("Rollover").Range("C3").Text, (NameText $wb "imp_Status")) } catch { }
}
# rollover paste, on the ROLLOVER card: the export block into the Outbox at A4, as values. Returns the Outbox address the copy link selects.
function FillOutbox($wb) {
  $ob = $wb.Worksheets.Item("Outbox"); Unlock $ob; Quiet
  $xb = NameCell $wb "xp_Block"; $xb.Copy() | Out-Null; $ob.Range("A4").PasteSpecial(-4163) | Out-Null    # xlPasteValues
  $xl.CalculateFull()
  $addr = ""
  foreach ($c in @("E13", "E12", "E14")) {
    $m = [regex]::Match([string]$wb.Worksheets.Item("Rollover").Range($c).Formula, "#'Outbox'!([A-Z]+\d+:[A-Z]+\d+)")
    if ($m.Success) { $addr = $m.Groups[1].Value; break }
  }
  if ($addr -eq "") { $addr = "A4:" + $xb.Cells.Item($xb.Rows.Count, $xb.Columns.Count).Address().Replace('$','') }
  Say "      Outbox filled; the copy link selects Outbox!$addr"
  return $addr
}
# the user's one copy and one paste: the Outbox block, plain paste at the yellow cell of the new workbook
function PasteBlock($old, [string]$addr, $new) {
  $ni = $new.Worksheets.Item("Import"); Unlock $ni          # before the copy: unprotecting a sheet empties the clipboard
  Quiet; $old.Activate(); $ob = $old.Worksheets.Item("Outbox"); $ob.Activate(); $ob.Range($addr).Copy() | Out-Null
  $new.Activate(); $ni.Activate(); $ni.Range("A4").Select() | Out-Null
  Quiet; $ni.Paste()                                 # plain Ctrl+V: works because the Outbox holds values
  $xl.CalculateFull()
  Say ("      pasted: status = " + (NameText $new "imp_Status") + " | formulas pasted = " + (NameText $new "imp_Formulas"))
}
# the block copies the IMPORT card asks Copilot to make: every line of the Import table that names a Copy from and
# a Copy to (tables from Landing, settings from SettingsIn), as values
function FileBlocks($wb) {
  $imp = $wb.Worksheets.Item("Import"); $hdr = $imp.Range("A5:BZ5").Find("Copy from (values)")
  if ($null -eq $hdr) { throw "Import table header not found" }
  $plan = @()
  for ($r = 6; $r -le 21; $r++) {
    $from = [string]$imp.Cells.Item($r, $hdr.Column).Text; $to = [string]$imp.Cells.Item($r, $hdr.Column + 1).Text
    if ($from -ne "" -and $to -ne "" -and $from.Contains("!") -and $to.Contains("!")) { $plan += , @($from, $to) }
  }
  foreach ($p in $plan) { $b = $p[1].Split("!"); Unlock $wb.Worksheets.Item($b[0]) }     # all unlocking first: it empties the clipboard
  foreach ($p in $plan) {
    $a = $p[0].Split("!"); $b = $p[1].Split("!"); Quiet
    for ($try = 1; $try -le 4; $try++) {   # another program can hold the clipboard for a moment
      try { $wb.Worksheets.Item($a[0]).Range($a[1]).Copy() | Out-Null; $wb.Worksheets.Item($b[0]).Range($b[1]).PasteSpecial(-4163) | Out-Null; Say ("      block copy " + $p[0] + " -> " + $p[1]); break }
      catch { if ($try -eq 4) { Say ("      BLOCK COPY FAILED " + $p[0] + " -> " + $p[1] + " : " + $_.Exception.Message) } else { Start-Sleep -Milliseconds 700 } }
    }
  }
}
# IMPORT card: the year code and start date the Import sheet gives (suggested at a year end, carried in a version move)
function TakeYear($wb, $code, $start) {
  $yc = NameText $wb "imp_YearCode"; $sd = $null; try { $sd = (NameCell $wb "imp_StartDate").Value2 } catch { }
  if ($yc -ne "" -and $yc -notlike "(no name*") { $code = [double]$yc }
  if ($null -ne $sd -and [string]$sd -ne "") { $start = [double]$sd }
  $st = $wb.Worksheets.Item("Settings"); Unlock $st
  if ($null -ne $code) { SetV (NameCell $wb "cfg_FYCode") ([double]$code) }
  if ($null -ne $start) { SetV (NameCell $wb "cfg_HistoryStart") ([double]$start) }
  Say "      year code = $code | start date (serial) = $start"
}
# IMPORT card step 4: a link that names an old task id is pointed at the task whose PriorID equals it; no such task: emptied
function Relink($wb) {
  $t = $wb.Worksheets.Item("Tasks"); Unlock $t; $tc = Cols $t; $map = @{}; $ids = @{}
  for ($r = 2; $r -le 400; $r++) {
    $id = [string]$t.Cells.Item($r, [int]$tc["TaskID"]).Text; if ($id -eq "") { continue }
    $ids[$id] = 1; $pr = [string]$t.Cells.Item($r, [int]$tc["PriorID"]).Text; if ($pr -ne "") { $map[$pr] = $id }
  }
  $done = 0; $emptied = 0
  foreach ($pair in @(@("Tasks", "ParentID"), @("Tasks", "DependsOn"), @("Documents", "LinkedTask"), @("Notes", "FollowUpTaskID"))) {
    $ws = $wb.Worksheets.Item($pair[0]); Unlock $ws; $c = Cols $ws; if (-not $c.ContainsKey($pair[1])) { continue }
    for ($r = 2; $r -le 400; $r++) {
      $cell = $ws.Cells.Item($r, [int]$c[$pair[1]]); $v = [string]$cell.Text
      if ($v -eq "" -or $ids.ContainsKey($v)) { continue }
      if ($map.ContainsKey($v)) { SetV $cell ([string]$map[$v]); $done++ } else { [void]$cell.ClearContents(); $emptied++ }
    }
  }
  Say "      links re-pointed: $done | emptied: $emptied"
}
# ATTACH card, standing in for Copilot and its script: the old workbook's Export sheet, its head row and then each table (its TABLE
# row down to its last filled row), written as values into the same cells of the Import sheet. A formula that shows nothing writes
# nothing. Texts Excel would read as a number, date or time are written with a leading apostrophe, so text stays text (Excel itself
# is asked, in a scratch workbook).
function SetA($rng, $v) { $a = New-Object object[] 1; $a[0] = $v; [void]$rng.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $rng, $a) }
function ColL([int]$n) { $s = ""; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int](($n - $m - 1) / 26) }; $s }
$script:probeWs = $null
function AsHeld($vals) {
  if ($null -eq $script:probeWs) { $script:probeWs = $xl.Workbooks.Add().Worksheets.Item(1) }
  $n = $vals.GetLength(0); $m = $vals.GetLength(1)
  $pr = $script:probeWs.Range($script:probeWs.Cells.Item(1, 1), $script:probeWs.Cells.Item($n, $m)); $pr.NumberFormat = "General"
  SetA $pr $vals; $back = $pr.Value2; [void]$pr.Clear()
  for ($i = 1; $i -le $n; $i++) { for ($j = 1; $j -le $m; $j++) { $v = $vals[$i, $j]
      if ($v -is [string] -and $v -eq "") { $vals[$i, $j] = $null; continue }
      if ($v -is [string] -and $v -ne "" -and -not ($back[$i, $j] -is [string] -and [string]$back[$i, $j] -ceq $v)) { $vals[$i, $j] = "'" + $v } } }
  return , $vals
}
function ExportBands($ob) {
  $last = 11309; $a = $ob.Range("A1:AA$last").Value2; $heads = @()
  for ($r = 5; $r -le $last; $r++) { if ([string]$a[$r, 1] -eq "TABLE") { $heads += $r } }
  $bands = @()
  for ($k = 0; $k -lt $heads.Count; $k++) {
    $h = $heads[$k]; $stop = if ($k + 1 -lt $heads.Count) { $heads[$k + 1] - 1 } else { $last }
    $w = 0; for ($j = 1; $j -le 27; $j++) { if ($null -ne $a[$h, $j] -and [string]$a[$h, $j] -ne "") { $w = $j } }
    $lastFilled = $h
    for ($r = $stop; $r -gt $h; $r--) { $any = $false; for ($j = 1; $j -le 27; $j++) { if ($null -ne $a[$r, $j] -and [string]$a[$r, $j] -ne "") { $any = $true; break } }; if ($any) { $lastFilled = $r; break } }
    $bands += , @{ name = [string]$a[$h, 2]; head = $h; width = $w; last = $lastFilled }
  }
  return , $bands
}
function ImportHead($old, $new) {
  $ob = $old.Worksheets.Item("Export"); $imp = $new.Worksheets.Item("Import"); Unlock $imp; Quiet
  SetA $imp.Range("A4:G4") (AsHeld ($ob.Range("A4:G4").Value2))
  Say "      import: head row written"
}
function ImportBands($old, $new, [int]$from, [int]$to) {
  $ob = $old.Worksheets.Item("Export"); $imp = $new.Worksheets.Item("Import"); Unlock $imp; Quiet
  $bands = ExportBands $ob
  for ($k = $from; $k -le [math]::Min($to, $bands.Count - 1); $k++) {
    $b = $bands[$k]; $cl = ColL $b.width
    for ($s = $b.head; $s -le $b.last; $s += 500) {
      $e = [math]::Min($b.last, $s + 499)
      SetA $imp.Range("A$s`:$cl$e") (AsHeld ($ob.Range("A$s`:$cl$e").Value2))
    }
    Say ("      import: band " + $b.name + " rows " + $b.head + " to " + $b.last)
  }
  $xl.CalculateFull()
  Say ("      arrival: status = " + (NameText $new "imp_Status") + " | bands arrived " + (NameText $new "imp_BandsArrived") + " of " + (NameText $new "imp_BandsExpected"))
  return $bands.Count
}
function DateImport($wb, $serial) { $imp = $wb.Worksheets.Item("Import"); Unlock $imp; SetV (NameCell $wb "imp_Done") ([double]$serial); $xl.CalculateFull() }

try {
  $xl = New-Object -ComObject Excel.Application
  $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false; $xl.EnableEvents = $false; $xl.AlertBeforeOverwriting = $false
  $xl.Visible = $true; $xl.WindowState = -4143      # xlNormal
  # watchdog: if anything ever waits on a dialog, this Excel instance is closed after the time limit
  $xpid = [uint32]0; [void][PmW]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xpid)
  $watch = Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile", "-Command", "Start-Sleep -Seconds $($TimeoutMinutes * 60); Stop-Process -Id $xpid -Force -ErrorAction SilentlyContinue"
  Say ("Excel version " + $xl.Version + " build " + $xl.Build + ", process " + $xpid)
  # size the window in pixels, whatever the display scaling
  $xl.Left = 10; $xl.Top = 10; $xl.Width = 800; $xl.Height = 600; Start-Sleep -Milliseconds 400
  $r0 = New-Object PmW+RECT; [void][PmW]::GetWindowRect([IntPtr]$xl.Hwnd, [ref]$r0)
  $script:scale = ($r0.R - $r0.L) / 800.0
  $xl.Width = $WidthPx / $script:scale; $xl.Height = $HeightPx / $script:scale
  Say ("Window {0} x {1} px, {2:n3} px per point" -f $WidthPx, $HeightPx, $script:scale)

  # ------------------------------------------------------------------ A. the sample workbook as built
  $old = $null; $new = $null
  Stage "A. Sample workbook, as built: the front pages and the tables" {
    $script:old = OpenCopy $sample "PMOS FY26.xlsx"
    $xl.CalculateFull()
    foreach ($nm in @("s5-today", "s5-today-day", "s5-today-hard", "s5-today-coming", "s5-settings-notes", "s5-deadlines", "s5-deadlines-low", "s5-fileview", "s5-fileview-low", "s5-year", "s5-growth", "s5-growth-low",
                      "s5-settings", "s5-settings-cats", "s5-files", "s5-tasks", "s5-timelog")) { Cap $script:old $nm }
  }
  # ------------------------------------------------------------------ B. year end: the same workbook is last year's
  Stage "B. Year end: the wrong paste, the Outbox for the paste route, the import with settings, close" {
    $old = $script:old
    PutSetting $old "TodayOverride" (D 2026 12 31); $xl.CalculateFull()      # step 1: frozen at the fiscal year's last day
    Say ("      rollover kind: " + (NameText $old "cfg_RolloverKind"))
    RolloverSays $old "old, date frozen"
    Cap $old "s5-ye-old-prepare"; Cap $old "s5-ye-old-manifest"
    $blk = (NameCell $old "xp_Block").Address().Replace('$','')
    Cap $old "s5-ye-export" $blk
    $obAddr = FillOutbox $old                             # the paste route only
    Cap $old "s5-ye-outbox-filled" $obAddr
    Quiet; $old.Save()

    # the wrong way, on the paste route: a plain copy from the Export sheet (formulas) pasted into a fresh workbook.
    # Excel would ask "The name 'cfg_SchemaVersion' already exists" for every name; with DisplayAlerts off it
    # answers itself and cannot wait for anyone.
    $bad = OpenCopy $clean "PMOS FY27 wrong paste.xlsx"
    PutSetting $bad "TodayOverride" (D 2027 1 4)
    $bi = $bad.Worksheets.Item("Import"); Unlock $bi      # before the copy: unprotecting a sheet empties the clipboard
    Quiet; $old.Activate(); (NameCell $old "xp_Block").Copy() | Out-Null
    $bad.Activate(); $bi.Activate(); $bi.Range("A4").Select() | Out-Null
    Quiet; $bi.Paste()
    RolloverSays $bad "wrong paste"
    Cap $bad "s5-ye-wrong-formulas"
    Quiet; $bad.Close($false)

    # import year end: the new workbook runs no setup. The rows land in the same cells as a paste, so the pictures serve both routes.
    $script:new = OpenCopy $clean "PMOS FY27.xlsx"; $new = $script:new
    PutSetting $new "TodayOverride" (D 2027 1 4)
    $xl.CalculateFull()
    Cap $new "s5-ye-new-fresh"
    Cap $new "s5-ye-import-empty" "A4"
    ImportHead $old $new
    [void](ImportBands $old $new 0 2)
    RolloverSays $new "new, stopped part way"
    Cap $new "s5-ye-arrival-part"
    [void](ImportBands $old $new 3 20)
    RolloverSays $new "new, everything arrived"
    Cap $new "s5-ye-import-pasted" "A4"
    Cap $new "s5-ye-new-pasted"
    FileBlocks $new; TakeYear $new $null $null
    PutSetting $new "TodayOverride" (D 2027 1 4)          # never carried, and the copy of general settings may have blanked it
    RolloverSays $new "new, rows and settings filed"
    Relink $new; DateImport $new (D 2027 1 4)
    RolloverSays $new "new, links re-pointed, import dated"
    Say ("      not carried: " + (NameText $new "imp_NotCarried"))
    Cap $new "s5-ye-new-done"
    Cap $new "s5-ye-new-today"
    Cap $new "s5-ye-new-settings"
    # lock last year
    PutSetting $old "WorkbookStatus" "Closed"; $xl.CalculateFull()
    Cap $old "s5-ye-old-closed"
    Quiet; $new.Save(); $new.Close($false); $old.Save(); $old.Close($false)
  }

  # ------------------------------------------------------------------ C. a day's work in the sample workbook
  Stage "C. The sample through a day: morning, a note, a filing deadline, paging, tiles, docketed, a win, time" {
    $day = OpenCopy $sample "PMOS FY26 day.xlsx"
    $ts = $day.Worksheets.Item("Tasks"); Unlock $ts; $tc = Cols $ts
    foreach ($r in @(3, 4, 7, 8)) { SetV $ts.Cells.Item($r, [int]$tc["FocusDate"]) (D 2026 11 13) }
    $xl.CalculateFull(); Cap $day "s5-today-morning"
    $r = NextRow $day "Tasks"
    PutRow $day "Tasks" $r @{ FileNo = "900500-0003"; Title = "Draft reply list for Partner B"; Kind = "To-do"; Status = "Next"; Priority = "P2 High"
      DueDate = (D 2026 11 20); DueType = "Soft"; RequestedBy = "SAMPLE Partner B"; Source = "Call 2026-11-13"; Created = (D 2026 11 13) }
    PutRow $day "Notes" (NextRow $day "Notes") @{ Date = (D 2026 11 13); FileNo = "900500-0003"; NoteType = "Instruction"
      Summary = "Partner B called: wants the draft reply list by Friday"; Source = "Call 2026-11-13"; People = "SAMPLE Partner B" }
    $xl.CalculateFull(); Cap $day "s5-tasks-note"
    # a filing or service deadline (a hard date, Docketed N), and the one to-do that prepares it
    $h = $r + 1
    PutRow $day "Tasks" $h @{ FileNo = "900500-0003"; Title = "File and serve response to motion"; Kind = "Filing or service deadline"; Status = "Next"
      DueDate = (D 2026 12 9); DueType = "Hard"; SourceRule = "SAMPLE notice of motion served 2026-11-13"; Docketed = "N"; Created = (D 2026 11 13) }
    $xl.CalculateFull()
    $parent = [string]$ts.Cells.Item($h, [int]$tc["TaskID"]).Text
    PutRow $day "Tasks" ($h + 1) @{ FileNo = "900500-0003"; Title = "Prepare response to motion"; Kind = "To-do"; Status = "Next"
      DueDate = (D 2026 12 7); DueType = "Soft"; ParentID = $parent; Source = "Notice of motion 2026-11-13"; Created = (D 2026 11 13) }
    $xl.CalculateFull()
    Cap $day "s5-tasks-filing"; Cap $day "s5-today-filing"; Cap $day "s5-today-tile1"; Cap $day "s5-deadlines-filing"
    # the pagers, moved the way a click moves them: one less is the next page, or the next tile
    try {
      $td = $day.Worksheets.Item("Today"); Unlock $td
      $hard = PagerCell $day "Key dates:" 1
      SetV $hard ([double]($HOME_PAGE - 1)); $xl.CalculateFull(); Cap $day "s5-today-filing-p2"
      SetV $hard ([double]$HOME_PAGE)
      $tile = PagerCell $day "Next week" 0
      SetV $tile ([double]($HOME_PAGE - 1)); $xl.CalculateFull(); Cap $day "s5-today-tile2"
      SetV $tile ([double]($HOME_PAGE - 2)); $xl.CalculateFull(); Cap $day "s5-today-tile3"
      SetV $tile ([double]$HOME_PAGE); $xl.CalculateFull()
    } catch { Say "      paging captures failed: $($_.Exception.Message)" }
    # docketed, and who verified it
    SetV $ts.Cells.Item($h, [int]$tc["Docketed"]) "Y"; SetV $ts.Cells.Item($h, [int]$tc["VerifiedBy"]) "SAMPLE Clerk"
    $xl.CalculateFull(); Cap $day "s5-deadlines-docketed"
    # a win on the Growth page
    PutRow $day "Career" (NextRow $day "Career") @{ Date = (D 2026 11 12); Kind = "Win"; From = "SAMPLE Partner A"; FileNo = "900100-0001"
      What = "Issues list on the counterclaim adopted without changes."; MyRole = "Lead"; Impact = "Reply drafted from it the same week."
      Competency = "Judgment and problem-solving"; Status = "Closed"; EvidenceLink = "Email 2026-11-12" }
    $xl.CalculateFull(); Cap $day "s5-growth-win"; Cap $day "s5-growth-win-low"
    # time from an Intapp report: one new file, six entries over two days (all invented)
    PutRow $day "Files" (NextRow $day "Files") @{ FileNo = "900200-0002"; ShortName = "SAMPLE Dogwood v. Elm"; Client = "SAMPLE Dogwood Farms Ltd"; Status = "Active"; PracticeArea = "Commercial litigation"
      ResponsiblePartner = "SAMPLE Partner A"; MyRole = "Associate"; Stage = "Intake"; LastReviewed = (D 2026 11 13) }
    $t0 = NextRow $day "TimeLog"
    $rows = @(
      @((D 2026 11 5), "900100-0001", "Client billable", 2.4, "Draft reply to counterclaim: limitation defence", ""),
      @((D 2026 11 5), "900500-0003", "Client billable", 1.6, "Reveiw client delivery logs for 2025", ""),     # the typo is Intapp's: copied exactly
      @((D 2026 11 5), "ADMIN", "Professional development", 1.0, "Attend seminar on document discovery", "123 SAMPLE internal training"),
      @((D 2026 11 6), "900500-0003", "Client billable", 3.2, "Prepare for examination of witness", ""),
      @((D 2026 11 6), "900200-0002", "Client billable", 0.8, "Review new engagement and conflict search", ""),
      @((D 2026 11 6), "ADMIN", "Mentoring/recruiting", 0.5, "Meet student on research memo", "321 SAMPLE student mentoring"))
    for ($i = 0; $i -lt $rows.Count; $i++) {
      $e = $rows[$i]
      $v = @{ Date = $e[0]; FileNo = $e[1]; Category = $e[2]; Hours = $e[3]; Narrative = $e[4]; IntappStatus = "Released"; Source = "Intapp report" }
      if ($e[5] -ne "") { $v["IntappActivity"] = $e[5] }
      PutRow $day "TimeLog" ($t0 + $i) $v
    }
    # the Settings Intapp activity map gains the code that was asked about; TimeCheck gets Intapp's own figures
    try {
      $sd = $day.Worksheets.Item("Settings"); Unlock $sd
      for ($r = 55; $r -le 110; $r++) {
        if ([string]$sd.Cells.Item($r, 1).Text -eq "IntappCode") {
          $q = $r + 1; while ([string]$sd.Cells.Item($q, 1).Text -ne "") { $q++ }
          SetV $sd.Cells.Item($q, 1) ([double]321); SetV $sd.Cells.Item($q, 2) "SAMPLE student mentoring"; SetV $sd.Cells.Item($q, 3) "Mentoring/recruiting"; break
        }
      }
      $tk = $day.Worksheets.Item("TimeCheck"); Unlock $tk
      $hs = [double](NameCell $day "cfg_HistoryStart").Value2
      foreach ($d in @(@((D 2026 11 5), 5.0, 3), @((D 2026 11 6), 4.5, 3))) { $r = [int]($d[0] - $hs) + 2; SetV $tk.Cells.Item($r, 2) ([double]$d[1]); SetV $tk.Cells.Item($r, 3) ([double]$d[2]) }
      SetV $tk.Range("I2") (D 2026 11 5); SetV $tk.Range("I3") (D 2026 11 6); SetV $tk.Range("I4") ([double]9.5); SetV $tk.Range("I5") ([double]6)
    } catch { Say "      activity map or TimeCheck not filled: $($_.Exception.Message)" }
    $xl.CalculateFull(); Cap $day "s5-timelog-time"; Cap $day "s5-timecheck"; Cap $day "s5-settings-map"
    Quiet; $day.Save(); $day.Close($false)
  }

  # ------------------------------------------------------------------ D. setting up a blank workbook, mid-year
  Stage "D. Setup: a blank workbook, settings, files from a roster, this month's hours" {
    $su = OpenCopy $clean "Practice_Management_OS setup.xlsx"
    PutSetting $su "TodayOverride" (D 2026 11 25)
    $xl.CalculateFull()
    Cap $su "s5-setup-today-before"; Cap $su "s5-setup-settings-before"; Cap $su "s5-setup-files-before"
    PutSetting $su "Owner" "AB"; PutSetting $su "FYCode" ([double]26); PutSetting $su "MonthlyBillableTarget" ([double]140)
    PutSetting $su "IntappFirmClient" ([double]900000); PutSetting $su "HistoryStart" (D 2026 11 1)
    $xl.CalculateFull(); Cap $su "s5-setup-settings-after"
    PutRow $su "Files" 3 @{ FileNo = "900100-0001"; ShortName = "SAMPLE Acme v. Vendor Co."; Client = "SAMPLE Acme Holdings Ltd"; Status = "Active"; PracticeArea = "Commercial litigation"
      ResponsiblePartner = "SAMPLE Partner A"; MyRole = "Lead associate"; Stage = "Pleadings"; SubStage = "Reply to counterclaim in draft"; StageSince = (D 2026 10 5)
      NextAction = "Finish draft reply to counterclaim"; Opened = (D 2026 9 1); LastReviewed = (D 2026 11 25) }
    PutRow $su "Files" 4 @{ FileNo = "900500-0003"; ShortName = "SAMPLE Birch v. Cedar"; Client = "SAMPLE Birch Logistics Inc."; Status = "Active"; PracticeArea = "Commercial litigation"
      ResponsiblePartner = "SAMPLE Partner B"; MyRole = "Associate"; Stage = "Discovery"; SubStage = "Our list of documents in preparation"; StageSince = (D 2026 9 14)
      NextAction = "Draft list of documents"; Opened = (D 2026 6 15); LastReviewed = (D 2026 11 25) }
    $xl.CalculateFull(); Cap $su "s5-setup-files-after"
    $hist = @(
      @((D 2026 11 2), "900100-0001", "Client billable", 4.2, "Review counterclaim and outline reply", ""),
      @((D 2026 11 3), "900500-0003", "Client billable", 5.5, "Review client documents for list of documents", ""),
      @((D 2026 11 4), "900500-0003", "Client billable", 6.1, "Attend examination of defendant's representative", ""),
      @((D 2026 11 9), "900100-0001", "Client billable", 3.8, "Research limitation defence to counterclaim", ""),
      @((D 2026 11 10), "ADMIN", "Professional development", 1.0, "Attend seminar on document discovery", "123 SAMPLE internal training"),
      @((D 2026 11 16), "900500-0003", "Client billable", 5.9, "Draft schedule A to list of documents", ""),
      @((D 2026 11 17), "900100-0001", "Client billable", 6.4, "Draft reply to counterclaim", ""),
      @((D 2026 11 18), "900100-0001", "Client billable", 2.5, "Revise reply to counterclaim after partner comments", ""))
    for ($i = 0; $i -lt $hist.Count; $i++) {
      $e = $hist[$i]
      $v = @{ Date = $e[0]; FileNo = $e[1]; Category = $e[2]; Hours = $e[3]; Narrative = $e[4]; IntappStatus = "Released"; Source = "Intapp report" }
      if ($e[5] -ne "") { $v["IntappActivity"] = $e[5] }
      PutRow $su "TimeLog" (2 + $i) $v
    }
    $xl.CalculateFull(); Cap $su "s5-setup-timelog-after"; Cap $su "s5-setup-today-after"
    Quiet; $su.Save(); $su.Close($false)
  }

  # ------------------------------------------------------------------ E. a version move, mid-year
  Stage "E. Version move: the rollover kind, everything carried, time entries too" {
    $ov = OpenCopy $sample "PMOS 4.0 FY26.xlsx"; $xl.CalculateFull()
    Cap $ov "s5-vm-settings-before"
    PutSetting $ov "RolloverKind" "Version move"; $xl.CalculateFull()
    Say ("      rollover kind: " + (NameText $ov "cfg_RolloverKind"))
    Cap $ov "s5-vm-settings-kind"; Cap $ov "s5-vm-old-manifest"
    Quiet; $ov.Save()
    $nv2 = OpenCopy $clean "PMOS new version.xlsx"
    PutSetting $nv2 "TodayOverride" (D 2026 11 13); $xl.CalculateFull()
    ImportHead $ov $nv2; [void](ImportBands $ov $nv2 0 20)
    FileBlocks $nv2; TakeYear $nv2 $null $null
    PutSetting $nv2 "TodayOverride" (D 2026 11 13)
    $xl.CalculateFull(); Relink $nv2; DateImport $nv2 (D 2026 11 13)
    RolloverSays $nv2 "version move, import dated"
    Cap $nv2 "s5-vm-new-done"; Cap $nv2 "s5-vm-new-today"
    Quiet; $nv2.Save(); $nv2.Close($false); $ov.Close($false)
  }

  # ------------------------------------------------------------------ H. a text update: the update file, the paste, the status
  Stage "H. Text update: the update file, the Updates sheet before and after the paste, a damaged paste" {
    $upSrc = Join-Path $Src "practice-management-os-text-update.xlsx"
    if (-not (Test-Path $upSrc)) { Say "      skipped: no update file in $Src"; return }
    # the copy of the update file is edited first, so the paste makes a visible change: rule R1 reworded, its length
    # restated, the total raised by the same number, the text version set to 4.0.2
    $uf = OpenCopy $upSrc "text update.xlsx"; $us = $uf.Worksheets.Item("Update"); Unlock $us
    $newR1 = "The tables of this workbook are the only source of truth. Emails, documents, screenshots and Intapp are evidence, not state."
    $oldLen = ([string]$us.Range("C10").Value2).Length
    SetV $us.Range("C10") $newR1; SetV $us.Range("B10") ([double]$newR1.Length)
    SetV $us.Range("E9") ([double]$us.Range("E9").Value2 + $newR1.Length - $oldLen)
    SetV $us.Range("B9") "4.0.2"
    foreach ($c in @("A1", "A4")) { SetV $us.Range($c) (([string]$us.Range($c).Value2).Replace("4.0.1", "4.0.2")) }
    $ublk = "A9:E50"; $um = [regex]::Match([string]$us.Range("A6").Formula, "#'Update'!([A-Z]+\d+:[A-Z]+\d+)"); if ($um.Success) { $ublk = $um.Groups[1].Value }
    Say "      the update block: $ublk"
    Cap $uf "s5-upd-file" $ublk
    $wu = OpenCopy $sample "PMOS FY26 update.xlsx"; $xl.CalculateFull()
    $ws = $wu.Worksheets.Item("Updates")
    Say ("      before: " + (NameText $wu "upd_Status"))
    Cap $wu "s5-upd-before" "A9"
    # the user's copy and paste. The sheet stays protected: the paste zone is unlocked, and unprotecting would empty the clipboard.
    Quiet; $uf.Activate(); $us.Activate(); $us.Range($ublk).Copy() | Out-Null
    $wu.Activate(); $ws.Activate()
    Quiet; $ws.Paste($ws.Range("A9"))
    $xl.CalculateFull()
    Say ("      after the paste: " + (NameText $wu "upd_Status"))
    Cap $wu "s5-upd-after" "A9"
    Cap $wu "s5-upd-today"
    # a damaged paste: one character lost from one line. The update is not used and the status names the row.
    $t = [string]$ws.Range("C12").Value2
    SetV $ws.Range("C12") $t.Substring(0, $t.Length - 1); $xl.CalculateFull()
    Say ("      damaged: " + (NameText $wu "upd_Status"))
    Cap $wu "s5-upd-bad" "A9"
    Quiet; $wu.Save(); $wu.Close($false); $uf.Close($false)
  }
  Say ""; Say ("FINISHED: {0} captures" -f $script:n)
}
catch { Say ("ERROR: " + $_.Exception.Message + " @ line " + $_.InvocationInfo.ScriptLineNumber) }
finally {
  try { ($geo | ConvertTo-Json -Depth 6) | Set-Content -Path (Join-Path $Out "geometry.json") -Encoding utf8 } catch { Say "could not write geometry.json" }
  if ($null -ne $xl) {
    try { $xl.DisplayAlerts = $false; foreach ($w in @($xl.Workbooks)) { $w.Close($false) }; $xl.Quit() } catch { }
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch { }
  }
  if ($null -ne $watch) { try { Stop-Process -Id $watch.Id -Force -ErrorAction SilentlyContinue } catch { } }
}
