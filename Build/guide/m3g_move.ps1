# M3.G and M3.H in real Excel. Two moves of the built sample into a fresh copy of the built template, with the script doing
# what Copilot does (fill the Outbox; make the copies the Import table lists; set the year code and start date; date the import):
#   B  the sample, Rollover kind "Version move", with about 200 extra time rows
#   C  the sample, Rollover kind "Year end"
# Then open times and sizes (M3G_TIMES). Touches only files in guide\m3g. Quits only its own Excel.
# Run by hand after build.py: powershell -NoProfile -File m3g_move.ps1 (a local-scripts policy such as RemoteSigned is enough).
$ErrorActionPreference = "Stop"
$Out = Join-Path $PSScriptRoot "m3g"; New-Item -ItemType Directory -Force $Out | Out-Null
$Src = Join-Path $PSScriptRoot "..\..\out"   # <repo>\out, where python build.py ..\out writes
$log = Join-Path $Out $(if ($env:M3G_ONLY_C) { "log_c.txt" } else { "log.txt" }); Set-Content -Path $log -Value "" -Encoding utf8
function Say($t) { Add-Content -Path $log -Value $t -Encoding utf8; Write-Output $t }
function NameVal($wb, $n) { try { [string]$wb.Names.Item($n).RefersToRange.Value2 } catch { "(no name $n)" } }
function SetV($rng, $v) { [void]$rng.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $rng, @($v)) }
function Col($ws, $name) { $h = $ws.Range("A1:AZ1").Value2; for ($j = 1; $j -le 52; $j++) { if ([string]$h[1, $j] -eq $name) { return $j } }; throw "no column $name on " + $ws.Name }
function Relink($wb) {
  # IMPORT card step 4: a link that names an old task id is pointed at the task whose PriorID equals it; no such task: emptied
  $t = $wb.Worksheets.Item("Tasks"); $n = Used $t "B" 2; $cid = Col $t "TaskID"; $cpr = Col $t "PriorID"; $map = @{}; $ids = @{}
  for ($r = 2; $r -le 1 + $n; $r++) { $id = [string]$t.Cells.Item($r, $cid).Value2; $pr = [string]$t.Cells.Item($r, $cpr).Value2; $ids[$id] = 1; if ($pr -ne "") { $map[$pr] = $id } }
  $done = 0; $emptied = 0
  foreach ($pair in @("Tasks", "ParentID"), @("Tasks", "DependsOn"), @("Documents", "LinkedTask"), @("Notes", "FollowUpTaskID")) {
    $ws = $wb.Worksheets.Item($pair[0]); $c = Col $ws $pair[1]; $m = Used $ws "B" 2
    for ($r = 2; $r -le 1 + $m; $r++) { $v = [string]$ws.Cells.Item($r, $c).Value2; if ($v -eq "" -or $ids.ContainsKey($v)) { continue }
      if ($map.ContainsKey($v)) { SetV $ws.Cells.Item($r, $c) ([string]$map[$v]); $done++ } else { [void]$ws.Cells.Item($r, $c).ClearContents(); $emptied++ } }
  }
  Say ("links re-pointed: $done | emptied: $emptied")
}
function Num($wb, $label) {
  $ws = $wb.Worksheets.Item("Numbers"); $a = $ws.Range("A1:B260").Value2
  for ($i = 1; $i -le 260; $i++) { if ([string]$a[$i, 1] -eq $label) { return [string]$a[$i, 2] } }
  return "(no row)"
}
$LABELS = "Billable hours MTD", "Hours counted to target MTD", "Billable hours YTD", "Hours counted to target YTD", "Non-billable hours YTD", "Data issues", "Writes blocked", "Health"
function Figures($wb) { ($LABELS | ForEach-Object { $_ + "=" + (Num $wb $_) }) -join " | " }
function RollPage($wb, $rows) {
  $ro = $wb.Worksheets.Item("Rollover")
  foreach ($r in $rows) { Say ("    " + ([string]$ro.Range("B$r").Text).PadRight(18) + ([string]$ro.Range("C$r").Text).PadRight(30) + [string]$ro.Range("E$r").Text) }
}
function Used($ws, $col, $first) { $n = 0; $v = $ws.Range("$col$first`:$col" + ($first + 3600)).Value2; for ($i = 1; $i -le 3600; $i++) { if ($null -ne $v[$i, 1] -and [string]$v[$i, 1] -ne "") { $n++ } }; $n }

function DoMove($xl, $tag, $oldSrc, $kind, $addTime) {
  Say ""; Say "=============== $tag ==============="
  $po = Join-Path $Out "$tag old.xlsx"; $pn = Join-Path $Out "$tag new.xlsx"
  Copy-Item $oldSrc $po -Force; Copy-Item (Join-Path $Src "Practice_Management_OS.xlsx") $pn -Force
  $sw = [Diagnostics.Stopwatch]::StartNew(); $old = $xl.Workbooks.Open($po); Say ("old opened in " + [int]$sw.Elapsed.TotalSeconds + " s")
  if ($kind) { SetV $old.Names.Item("cfg_RolloverKind").RefersToRange ([string]$kind); Say "old: Rollover kind set to $kind" }
  if ($addTime) {
    $tl = $old.Worksheets.Item("TimeLog"); $have = Used $tl "B" 2; $first = 2 + $have
    $files = $tl.Range("C2:C" + (1 + $have)).Value2; $cats = $tl.Range("E2:E" + (1 + $have)).Value2
    $days = @(); $d = [datetime]"2026-09-01"; while ($d -le [datetime]"2026-11-12") { if ($d.DayOfWeek -ne "Saturday" -and $d.DayOfWeek -ne "Sunday") { $days += $d }; $d = $d.AddDays(1) }
    $n = $days.Count * 4; $arr = New-Object 'object[,]' $n, 11; $i = 0
    foreach ($day in $days) { foreach ($k in 0..3) {
        $pick = 1 + ($i % $have)
        $arr[$i, 0] = [double]$day.ToOADate(); $arr[$i, 1] = [string]$files[$pick, 1]; $arr[$i, 2] = $null; $arr[$i, 3] = [string]$cats[$pick, 1]
        $arr[$i, 4] = [double](0.5 + 0.5 * ($i % 4)); $arr[$i, 5] = "SAMPLE entry " + ($i + 1); $arr[$i, 6] = "Released"; $arr[$i, 7] = "Manual"
        $arr[$i, 8] = $null; $arr[$i, 9] = $null; $arr[$i, 10] = [double]($first + $i); $i++ } }
    $xl.Calculation = -4135; for ($r = 0; $r -lt $n; $r++) { for ($c = 0; $c -lt 11; $c++) { if ($null -ne $arr[$r, $c]) { SetV $tl.Cells.Item($first + $r, 2 + $c) $arr[$r, $c] } } }
    $xl.Calculation = -4105; Say ("old: added $n time rows (now " + (Used $tl "B" 2) + ")")
  }
  $sw.Restart(); $xl.CalculateFull(); Say ("old full calculation " + [int]$sw.Elapsed.TotalSeconds + " s")
  $oldFig = Figures $old; Say ("old figures: " + $oldFig)
  # Copilot, on rollover: the export block into the Outbox as plain values
  $blk = $old.Names.Item("xp_Block").RefersToRange; $addr = $blk.Address($false, $false)
  Say ("export block " + $addr + " | rows sent " + (NameVal $old "xp_Rows") + " | cut off " + (NameVal $old "xp_CutOff"))
  $sw.Restart(); $blk.Copy() | Out-Null; $old.Worksheets.Item("Outbox").Range("A4").PasteSpecial(-4163) | Out-Null; $xl.Calculate()
  Say ("outbox filled in " + [int]$sw.Elapsed.TotalSeconds + " s | status: " + (NameVal $old "ob_Status") + " | differ " + (NameVal $old "ob_Differ"))
  Say "  old Rollover page:"; RollPage $old (10..14)
  # the user: copy the Outbox block, plain paste at the yellow cell
  $new = $xl.Workbooks.Open($pn)
  $old.Activate(); $old.Worksheets.Item("Outbox").Activate(); $old.Worksheets.Item("Outbox").Range($addr).Copy() | Out-Null
  $new.Activate(); $imp = $new.Worksheets.Item("Import"); $imp.Activate(); $imp.Range("A4").Select() | Out-Null
  $sw.Restart(); $imp.Paste(); $xl.CalculateFull(); Say ("plain paste and calculation " + [int]$sw.Elapsed.TotalSeconds + " s")
  Say ("import status: " + (NameVal $new "imp_Status") + " | pasted " + (NameVal $new "imp_Pasted") + " | differ " + (NameVal $new "imp_Differ") + " | formulas " + (NameVal $new "imp_Formulas") + " | complete " + (NameVal $new "imp_Complete"))
  Say ("kind: " + (NameVal $new "imp_Kind") + " | year code " + (NameVal $new "imp_YearCode") + " | start " + (NameVal $new "imp_StartDate") + " | note: " + (NameVal $new "imp_YearNote"))
  Say ("settings band rows " + (NameVal $new "imp_SettingsBand") + " | rows in block " + (NameVal $new "imp_Rows") + " | unknown rows " + (NameVal $new "imp_UnknownRows"))
  Say "  new Rollover page after paste:"; RollPage $new (18..20)
  # Copilot, on import: the copies the Import table lists, in order, as values
  $plan = @(); foreach ($r in 6..19) { $f = [string]$imp.Range("AQ$r").Text; $t = [string]$imp.Range("AR$r").Text; if ($f -ne "") { $plan += , @([string]$imp.Range("AM$r").Text, $f, $t, [string]$imp.Range("AN$r").Text, [string]$imp.Range("AP$r").Text) } }
  $sw.Restart()
  foreach ($p in $plan) {
    $a = $p[1].Split("!"); $b = $p[2].Split("!")
    try { $new.Worksheets.Item($a[0]).Range($a[1]).Copy() | Out-Null; $new.Worksheets.Item($b[0]).Range($b[1]).PasteSpecial(-4163) | Out-Null
      Say ("  copy " + $p[0].PadRight(18) + $p[1].PadRight(28) + "-> " + $p[2].PadRight(16) + "pasted " + $p[3] + " (" + $p[4] + ")") }
    catch { Say ("  COPY FAILED " + $p[0] + " " + $p[1] + " -> " + $p[2] + " : " + $_.Exception.Message) }
  }
  $yc = NameVal $new "imp_YearCode"; $sd = $new.Names.Item("imp_StartDate").RefersToRange.Value2
  if ($yc -ne "") { SetV $new.Names.Item("cfg_FYCode").RefersToRange ([double]$yc) }
  if ($null -ne $sd -and [string]$sd -ne "") { SetV $new.Names.Item("cfg_HistoryStart").RefersToRange ([double]$sd) }
  $xl.CalculateFull(); Say ("copies and calculation " + [int]$sw.Elapsed.TotalSeconds + " s")
  Say ("after copies: " + (NameVal $new "imp_Status") + " | differ " + (NameVal $new "imp_Differ") + " | not carried " + (NameVal $new "imp_NotCarried") + " | settings differ " + (NameVal $new "imp_SettingsDiffer"))
  foreach ($r in 6..19) { Say ("    " + ([string]$imp.Range("AM$r").Text).PadRight(18) + "pasted " + ([string]$imp.Range("AN$r").Value2).PadRight(6) + "differ " + ([string]$imp.Range("AO$r").Value2).PadRight(6) + ([string]$imp.Range("AP$r").Text).PadRight(22) + "not carried " + [string]$imp.Range("AT$r").Value2) }
  Relink $new; $xl.CalculateFull(); Say ("after links: Data issues " + (Num $new "Data issues") + " | differ " + (NameVal $new "imp_Differ") + " | " + (NameVal $new "imp_Status"))
  # date the import
  SetV $new.Names.Item("imp_Done").RefersToRange ([double](Get-Date).Date.ToOADate()); $xl.CalculateFull()
  Say ("dated: " + (NameVal $new "imp_Status")); Say "  new Rollover page, done:"; RollPage $new (18..20)
  $newFig = Figures $new; Say ("new figures: " + $newFig); Say ("figures equal to old: " + ($newFig -eq $oldFig))
  # settings old against new
  $so = $old.Worksheets.Item("Settings"); $sn = $new.Worksheets.Item("Settings"); $diff = @()
  foreach ($r in 5..37) { $k = [string]$so.Range("A$r").Text; $vo = [string]$so.Range("B$r").Value2; $vn = [string]$sn.Range("B$r").Value2; if ($vo -ne $vn) { $diff += "$k old[$vo] new[$vn]" } }
  Say ("general settings that differ (" + $diff.Count + "): " + ($diff -join " ; "))
  foreach ($rg in "A53:D67", "A71:C110", "AA3:BA42", "E16:F75", "Q3:R15") {
    $vo = $so.Range($rg).Value2; $vn = $sn.Range($rg).Value2; $d = 0
    for ($i = 1; $i -le $vo.GetLength(0); $i++) { for ($j = 1; $j -le $vo.GetLength(1); $j++) { if ([string]$vo[$i, $j] -ne [string]$vn[$i, $j]) { $d++ } } }
    Say ("    Settings!$rg cells differing old against new: $d")
  }
  foreach ($t in "Files", "Tasks", "TimeLog", "Notes", "Contacts", "Documents", "Activities", "Career") {
    $c = if ($t -eq "Files") { "A" } else { "B" }; $f = if ($t -eq "Files") { 3 } else { 2 }
    Say ("    rows " + $t.PadRight(12) + "old " + ([string](Used $old.Worksheets.Item($t) $c $f)).PadRight(6) + "new " + (Used $new.Worksheets.Item($t) $c $f))
  }
  if ($addTime -or $kind -eq "Version move") {
    $n = Used $new.Worksheets.Item("TimeLog") "B" 2; $a = $old.Worksheets.Item("TimeLog").Range("A2:N" + (1 + $n)).Value2; $b = $new.Worksheets.Item("TimeLog").Range("A2:N" + (1 + $n)).Value2; $d = 0
    for ($i = 1; $i -le $n; $i++) { for ($j = 1; $j -le 14; $j++) { if ([string]$a[$i, $j] -ne [string]$b[$i, $j]) { $d++ } } }
    Say ("    TimeLog cells (ids, values, computed) differing old against new over $n rows: $d")
  }
  $errs = 0; foreach ($n in "Today", "Key Dates", "File view", "Year", "Growth", "Rollover") { $v = $new.Worksheets.Item($n).UsedRange.Value2; foreach ($x in $v) { if ($x -is [int] -and $x -lt 0 -and $x -gt -2146826300) { $errs++ } } }
  Say ("    error values on new front pages: $errs")
  $old.Close($false); $sw.Restart(); $new.Save(); Say ("new saved in " + [int]$sw.Elapsed.TotalSeconds + " s, " + [int]((Get-Item $pn).Length / 1024) + " KB"); $new.Close($false)
  $sw.Restart(); $re = $xl.Workbooks.Open($pn); Say ("new reopened in " + [math]::Round($sw.Elapsed.TotalSeconds, 1) + " s | status " + (NameVal $re "imp_Status") + " | health " + (Num $re "Health")); $re.Close($false)
}

function OpenTime($xl, $label, $path) {
  $tmp = Join-Path $Out "time.xlsx"; $t = @()
  foreach ($i in 1..3) { Copy-Item $path $tmp -Force; $sw = [Diagnostics.Stopwatch]::StartNew(); $wb = $xl.Workbooks.Open($tmp); $t += [math]::Round($sw.Elapsed.TotalSeconds, 1)
    if ($i -eq 3) { $sw.Restart(); $xl.CalculateFull(); $full = [math]::Round($sw.Elapsed.TotalSeconds, 1); $wb.Save(); $wb.Close($false); $sw.Restart(); $wb = $xl.Workbooks.Open($tmp); $again = [math]::Round($sw.Elapsed.TotalSeconds, 1); $kb = [int]((Get-Item $tmp).Length / 1024) }
    $wb.Close($false) }
  Say ($label.PadRight(16) + "as built " + [int]((Get-Item $path).Length / 1024) + " KB | first open " + ($t -join ", ") + " s | full calculation $full s | after Excel saves it: $kb KB, opens in $again s")
}

$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  Say ("Excel " + $xl.Version + " build " + $xl.Build)
  Say ""; Say "=============== M3.H open times ==============="
  if ($env:M3G_TIMES) { OpenTime $xl "sample" (Join-Path $Src "Practice_Management_OS_Sample.xlsx") }
  if ($env:M3G_TIMES) { OpenTime $xl "template" (Join-Path $Src "Practice_Management_OS.xlsx") }
  if (-not $env:M3G_ONLY_C) { DoMove $xl "B version move" (Join-Path $Src "Practice_Management_OS_Sample.xlsx") "Version move" $true }
  DoMove $xl "C year end" (Join-Path $Src "Practice_Management_OS_Sample.xlsx") $null $false
  Say ""; Say "FINISHED"
} catch { Say ("ERROR: " + $_.Exception.Message + " @ line " + $_.InvocationInfo.ScriptLineNumber) }
finally { try { foreach ($w in @($xl.Workbooks)) { $w.Close($false) } } catch { }; try { $xl.Quit() } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
