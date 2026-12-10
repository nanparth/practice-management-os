# M4 in real Excel: paste the shipped text update into a copy of the sample, damage it, clear it. Sheets stay protected.
# Run by hand after build.py: powershell -NoProfile -File m4_update.ps1 (a local-scripts policy such as RemoteSigned is enough).
$ErrorActionPreference = "Stop"
$Out = Join-Path $PSScriptRoot "m4"; New-Item -ItemType Directory -Force $Out | Out-Null
$log = Join-Path $Out "log.txt"; Set-Content -Path $log -Value "" -Encoding utf8
function Say($t) { Add-Content -Path $log -Value $t -Encoding utf8; Write-Output $t }
function SetV($rng, $v) { [void]$rng.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $rng, @($v)) }
function NameVal($wb, $n) { [string]$wb.Names.Item($n).RefersToRange.Value2 }
function State($xl, $wb, $label) {
  $xl.CalculateFull()
  $r = [string]$wb.Worksheets.Item("Rules").Range("B4").Value2; $c = [string]$wb.Worksheets.Item("Cards").Range("D3").Value2; $t = $wb.Worksheets.Item("Today")
  Say "--- $label"
  Say ("  status : " + (NameVal $wb "upd_Status")); Say ("  guard  : " + (NameVal $wb "upd_OK") + " | version in force: " + (NameVal $wb "upd_Version") + " | pasted cells: " + (NameVal $wb "upd_Pasted"))
  Say ("  Rules B4 (" + $r.Length + "): " + $r.Substring(0, [Math]::Min(70, $r.Length)))
  Say ("  Cards D3 (" + $c.Length + "): " + $c.Substring(0, [Math]::Min(70, $c.Length)).Replace("`n", " / "))
  $tv = $t.Range("B1:M40").Find("Rules and cards: text version")   # the line inside the Talk to Copilot panel
  Say ("  Today text version line: " + $(if ($null -ne $tv) { [string]$tv.Text } else { "(not found)" }))
  Say ("  Updates protected: " + $wb.Worksheets.Item("Updates").ProtectContents + " | Rules protected: " + $wb.Worksheets.Item("Rules").ProtectContents)
}
Copy-Item (Join-Path $PSScriptRoot "..\..\out\Practice_Management_OS_Sample.xlsx") (Join-Path $Out "sample.xlsx") -Force
Copy-Item (Join-Path $PSScriptRoot "..\..\out\practice-management-os-text-update.xlsx") (Join-Path $Out "update.xlsx") -Force
$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open((Join-Path $Out "sample.xlsx")); $up = $xl.Workbooks.Open((Join-Path $Out "update.xlsx"))
  State $xl $wb "as built"
  $zone = $wb.Names.Item("upd_Zone").RefersToRange; $addr = $zone.Address($false, $false); $us = $wb.Worksheets.Item("Updates")
  Say ("zone " + $addr + " | update file sheet: " + $up.Worksheets.Item(1).Name + " | A9 there: " + $up.Worksheets.Item(1).Range("A9").Text)
  # make the update differ from the built-in text, lengths restated, so a change is visible: only possible in the update file copy
  $src = $up.Worksheets.Item(1)
  $old = [string]$src.Range("C10").Value2; $new = "UPDATED WORDING. " + $old
  try { SetV $src.Range("C10") $new; SetV $src.Range("B10") ([double]$new.Length); SetV $src.Range("E9") ([double]([double]$src.Range("E9").Value2 + 17)); SetV $src.Range("B9") "4.0.9"; Say "update file copy edited: R1 reworded, version 4.0.9" }
  catch { Say ("could not edit the update copy: " + $_.Exception.Message) }
  $src.Range($addr).Copy() | Out-Null
  $wb.Activate(); $us.Activate(); $us.Paste($us.Range("A9"))
  State $xl $wb "after plain paste (Ctrl+V) of the update block"
  # damage one row: one more character than stated
  try { SetV $us.Range("C12") ([string]$us.Range("C12").Value2 + "x"); State $xl $wb "one character added to a pasted row" } catch { Say ("could not edit a pasted cell: " + $_.Exception.Message) }
  # clear the paste zone, as a user would: select the zone, Delete
  try { [void]$us.Range($addr).ClearContents(); State $xl $wb "paste zone cleared" } catch { Say ("COULD NOT CLEAR the zone under protection: " + $_.Exception.Message) }
  # paste again, save, reopen
  $up.Activate(); $src.Range($addr).Copy() | Out-Null; $wb.Activate(); $us.Activate(); [void]0
  try { $us.Paste($us.Range("A9")); State $xl $wb "pasted a second time" } catch { Say ("SECOND PASTE FAILED: " + $_.Exception.Message) }
  $up.Close($false); $wb.Save(); $wb.Close($false)
  $wb = $xl.Workbooks.Open((Join-Path $Out "sample.xlsx")); State $xl $wb "after save and reopen"; $wb.Close($false)
  Say "FINISHED"
} catch { Say ("ERROR: " + $_.Exception.Message + " @ line " + $_.InvocationInfo.ScriptLineNumber) }
finally { try { foreach ($w in @($xl.Workbooks)) { $w.Close($false) } } catch { }; try { $xl.Quit() } catch { } }
