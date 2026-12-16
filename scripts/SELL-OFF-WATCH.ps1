# SELL-OFF-WATCH.ps1
# The sell off watcher (built 12 Dec 2026 after the owner asked that a sell off be recognized as it happens, like 9:15 AM Central on Thursday 10 December). No tokens.
# Her definition: a sell off is heavy, broad selling that pushes the market down harder than a normal down day, in a rush, not a slow drift lower.
# Each run reads the 5 minute bars for SPY, QQQ and the VIX (Yahoo, free) and counts four signs. Three or more shows a Windows pop-up, once a day, and writes a log line.
#   1 Size: SPY down 1.0% or more, or QQQ down 1.5% or more, from the prior close (about 1.3 and 1.1 times a normal down day of 0.77% and 1.34%)
#   2 Breadth: SPY and QQQ both down 0.75% or more
#   3 Volume: either one trading at 1.3 times or more its usual pace for this time of day (the average of the prior five sessions)
#   4 Fear: the VIX up 10% or more from the prior close
#   5 Leg (added 15 Dec 2026): SPY and QQQ both down 0.75% or more from the day OPEN. A gap up hides a morning sell off when only the prior close is used.
# An alert needs three signs, or the leg together with volume (broad, heavy, in a rush: her definition).
# These four are guidelines for the alert, not her rule and not cutoffs for the answer. the owner's rule is the definition above.
# It only watches. It never places or changes a trade. Switch: -Replay yyyy-MM-dd prints what it would have said bar by bar for that day, with no pop-up.
param([string]$Replay = "", [switch]$NoToast, [switch]$Cloud, [string]$AsOf = "")
# -Cloud: the GitHub cloud version (12 Dec 2026, the owner: the dashboard must work with her computer off). No pop-up. It keeps its state in sell-off-state.txt in the repository,
#         and when three of four signs agree for the first time that day it writes sell-off-alert.txt, which the workflow turns into an immediate data update, a publish and an email.
# -AsOf "yyyy-MM-dd HH:mm": pretend it is that Central time (for testing only).
$h = @{ 'User-Agent' = 'Mozilla/5.0' }
$cen = [TimeZoneInfo]::FindSystemTimeZoneById("Central Standard Time")
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$log = Join-Path $here "sell-off-watch-log.txt"; $state = Join-Path $here "sell-off-watch-state.txt"
if ($Cloud) { $log = Join-Path (Get-Location) "sell-off-watch-log.txt"; $state = Join-Path (Get-Location) "sell-off-state.txt" }


# 16 Dec 2026, the owner: the alerts she got on her computer must also show on the dashboard. Every alert is added to selloff.js, which the page reads (the cloud writes it in the repository, this computer writes it in the dashboard folder and the publish merges the two).
$Out = "$env:ECON_OUT"
function Get-SoPath { if ($Cloud) { Join-Path (Get-Location) "selloff.js" } else { Join-Path $Out "selloff.js" } }
function Read-So {
  $o = [pscustomobject]@{ active = $null; alerts = @() }; $path = Get-SoPath
  if (Test-Path $path) { try { $j = ([IO.File]::ReadAllText($path) -replace '^\uFEFF', '' -replace '^\s*window\.SELLOFF\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json; $o.active = $j.active; $o.alerts = @($j.alerts) } catch { } }
  $o
}
function Write-So($o) {
  $list = @($o.alerts | Sort-Object { $_.day + $_.tm } | Select-Object -Last 40)
  $json = (@{ active = $o.active; alerts = $list } | ConvertTo-Json -Depth 5 -Compress)
  [IO.File]::WriteAllText((Get-SoPath), ("window.SELLOFF = " + $json + ";"), (New-Object System.Text.UTF8Encoding($true)))
}
function Set-SoField($e, $name, $val) { if ($e.PSObject.Properties[$name]) { $e.$name = $val } else { $e | Add-Member -NotePropertyName $name -NotePropertyValue $val } }
function Get-Bars($sym) {
  $r = Invoke-RestMethod ("https://query1.finance.yahoo.com/v8/finance/chart/{0}?range=10d&interval=5m" -f $sym) -Headers $h -TimeoutSec 40
  $x = $r.chart.result[0]; $q = $x.indicators.quote[0]; $rows = @()
  for ($i = 0; $i -lt $x.timestamp.Count; $i++) {
    if ($null -eq $q.close[$i]) { continue }
    $c = [TimeZoneInfo]::ConvertTimeFromUtc([DateTimeOffset]::FromUnixTimeSeconds([long]$x.timestamp[$i]).UtcDateTime, $cen)
    $rows += [pscustomobject]@{ day = $c.ToString("yyyy-MM-dd"); tm = $c.ToString("HH:mm"); o = [double]$(if ($null -eq $q.open[$i]) { $q.close[$i] } else { $q.open[$i] }); c = [double]$q.close[$i]; v = [double]$(if ($null -eq $q.volume[$i]) { 0 } else { $q.volume[$i] }) }
  }
  $rows
}
function Show-Toast($title, $body) {
  if ($NoToast) { return }
  [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null
  [Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime] | Out-Null
  $t = [security.securityelement]::Escape($title); $b = [security.securityelement]::Escape($body)
  $xml = New-Object Windows.Data.Xml.Dom.XmlDocument
  $xml.LoadXml("<toast scenario=`"reminder`"><visual><binding template=`"ToastGeneric`"><text>$t</text><text>$b</text></binding></visual><audio src=`"ms-winsoundevent:Notification.Reminder`"/></toast>")
  [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe').Show([Windows.UI.Notifications.ToastNotification]::new($xml))
}

$now = [TimeZoneInfo]::ConvertTime((Get-Date), $cen)
if ($AsOf) { $now = [datetime]::Parse($AsOf) }
if (-not $Replay) {
  if ($now.DayOfWeek -in 'Saturday', 'Sunday' -or $now.TimeOfDay -lt [TimeSpan]::FromMinutes(8 * 60 + 30) -or $now.TimeOfDay -gt [TimeSpan]::FromMinutes(15 * 60 + 5)) { exit }
}
try { $B = @{ SPY = Get-Bars 'SPY'; QQQ = Get-Bars 'QQQ'; VIX = Get-Bars '^VIX' } } catch { Add-Content $log ("{0}  could not read Yahoo: {1}" -f $now.ToString("yyyy-MM-dd HH:mm"), $_.Exception.Message); exit }

if ($AsOf) {   # test only: drop every bar after the pretend time
  $ad = $now.ToString("yyyy-MM-dd"); $at = $now.ToString("HH:mm")
  foreach ($k in @($B.Keys)) { $B[$k] = @($B[$k] | Where-Object { $_.day -lt $ad -or ($_.day -eq $ad -and $_.tm -le $at) }) }
}
function Read-At($sym, $day, $tm) {
  $rows = $B[$sym]; $days = @($rows | Group-Object day | Sort-Object Name)
  $idx = -1; for ($k = 0; $k -lt $days.Count; $k++) { if ($days[$k].Name -eq $day) { $idx = $k } }
  if ($idx -lt 1) { return $null }
  $prev = ($days[$idx - 1].Group | Select-Object -Last 1).c
  $bars = @($days[$idx].Group | Where-Object { $_.tm -le $tm }); if (-not $bars.Count) { return $null }
  $last = $bars[-1]; $chg = ($last.c / $prev - 1) * 100
  $cum = ($bars | Measure-Object v -Sum).Sum
  $prior = @($days[([math]::Max(0, $idx - 5))..($idx - 1)])
  $pp = @($prior | ForEach-Object { ($_.Group | Where-Object { $_.tm -le $tm } | Measure-Object v -Sum).Sum }); $avg = ($pp | Measure-Object -Average).Average
  $fromOpen = ($last.c / $bars[0].o - 1) * 100
  [pscustomobject]@{ chg = $chg; fromOpen = $fromOpen; pace = $(if ($avg -gt 0) { $cum / $avg } else { 0 }); price = $last.c }
}
function Score($day, $tm) {
  $s = Read-At 'SPY' $day $tm; $q = Read-At 'QQQ' $day $tm; $v = Read-At 'VIX' $day $tm
  if (-not $s -or -not $q) { return $null }
  $signs = @()
  if ($s.chg -le -1.0 -or $q.chg -le -1.5) { $signs += "size" }
  if ($s.chg -le -0.75 -and $q.chg -le -0.75) { $signs += "breadth" }
  if ($s.pace -ge 1.3 -or $q.pace -ge 1.3) { $signs += "volume" }
  if ($v -and $v.chg -ge 10) { $signs += "fear" }
  if ($s.fromOpen -le -0.75 -and $q.fromOpen -le -0.75) { $signs += "leg" }
  $hit = ($signs.Count -ge 3) -or (($signs -contains "leg") -and ($signs -contains "volume"))
  [pscustomobject]@{ hit = $hit; n = $signs.Count; signs = ($signs -join ", "); spy = $s.chg; qqq = $q.chg; spyPace = $s.pace; qqqPace = $q.pace; vix = $(if ($v) { $v.chg } else { $null }) }
}

if ($Replay) {
  $times = @($B['SPY'] | Where-Object { $_.day -eq $Replay } | ForEach-Object { $_.tm })
  $first = $null
  foreach ($tm in $times) { $r = Score $Replay $tm; if ($r -and $r.hit -and -not $first) { $first = $tm; "{0} {1} CT: ALERT, {2} signs ({3}). SPY {4:N2}%, QQQ {5:N2}%, volume pace {6:N2}x / {7:N2}x, VIX {8:+0.0;-0.0}%" -f $Replay, $tm, $r.n, $r.signs, $r.spy, $r.qqq, $r.spyPace, $r.qqqPace, $r.vix } }
  if (-not $first) { $end = Score $Replay $times[-1]; "{0}: no alert all day. Close read: SPY {1:N2}%, QQQ {2:N2}%, signs: {3}" -f $Replay, $end.spy, $end.qqq, $(if ($end.signs) { $end.signs } else { "none" }) }
  exit
}

$day = ($B['SPY'] | Select-Object -Last 1).day; $tm = ($B['SPY'] | Select-Object -Last 1).tm
if ($day -ne $now.ToString("yyyy-MM-dd")) { exit }
$r = Score $day $tm; if (-not $r) { exit }
Add-Content $log ("{0} {1} CT  signs {2} ({3})  SPY {4:N2}%  QQQ {5:N2}%  pace {6:N2}x/{7:N2}x" -f $day, $tm, $r.n, $(if ($r.signs) { $r.signs } else { "none" }), $r.spy, $r.qqq, $r.spyPace, $r.qqqPace)
$so = Read-So; $push = $false
if ($Cloud -and $so.active -and $so.active.day -ne $day) {   # an alert left over from an earlier day: close it at the bell
  $old = @($so.alerts | Where-Object { $_.day -eq $so.active.day } | Select-Object -Last 1); if ($old.Count -and -not $old[0].end) { Set-SoField $old[0] 'end' '15:00' }
  $so.active = $null; Write-So $so; $push = $true
}
$done = if (Test-Path $state) { (Get-Content $state -First 1) } else { "" }
if ($r.hit -and $done -ne $day) {
  Set-Content $state $day
  if ($Cloud) { Set-Content "sell-off-alert.txt" ("SELL OFF {0} {1} CT. SPY {2:N2}%, QQQ {3:N2}%. Signs: {4}." -f $day, $tm, $r.spy, $r.qqq, $r.signs) }
  # 16 Dec 2026, the owner: the alert flashes above the charts while it lasts and then goes into the Sell offs list. The cloud keeps the alert open; this computer only records that it began.
  $so.alerts = @($so.alerts) + [pscustomobject]@{ day = $day; tm = $tm; end = ""; spy = [math]::Round($r.spy, 2); qqq = [math]::Round($r.qqq, 2); signs = $r.signs }
  if ($Cloud) { $so.active = [pscustomobject]@{ day = $day; tm = $tm; spy = [math]::Round($r.spy, 2); qqq = [math]::Round($r.qqq, 2); signs = $r.signs; calm = 0 }; $push = $true }
  try { Write-So $so } catch { Add-Content $log ("{0} {1} CT  could not write selloff.js: {2}" -f $day, $tm, $_.Exception.Message) }
  Show-Toast "Shea: possible SELL OFF now" ("{0} CT. SPY {1:N2}%, QQQ {2:N2}%. Signs: {3}. Ask me and I will read it." -f $tm, $r.spy, $r.qqq, $r.signs)
  Add-Content $log ("{0} {1} CT  ALERT shown" -f $day, $tm)
} elseif ($Cloud -and $so.active -and $so.active.day -eq $day) {
  $a = $so.active; $e = @($so.alerts | Where-Object { $_.day -eq $day } | Select-Object -Last 1)
  if ($e.Count) { if ($r.spy -lt $e[0].spy) { $e[0].spy = [math]::Round($r.spy, 2) }; if ($r.qqq -lt $e[0].qqq) { $e[0].qqq = [math]::Round($r.qqq, 2) } }
  # 16 Dec 2026, the owner: the alert stays on the page until 10 PM Central, and Sell Off History shows when the sell off ENDED. The sell off is counted as ended at the last check that still showed 2 or more signs (it is written at the 3:00 PM bell, so a sell off still going at the bell ends at the bell).
  if ($r.n -ge 2) { if ($a.PSObject.Properties['last']) { $a.last = $tm } else { $a | Add-Member -NotePropertyName last -NotePropertyValue $tm } }
  if ($tm -ge "15:00" -and $e.Count -and -not $e[0].end) { $endAt = if ($a.PSObject.Properties['last'] -and $a.last) { $a.last } else { $tm }; Set-SoField $e[0] 'end' $endAt; $push = $true; Add-Content $log ("{0} {1} CT  sell off ended {2} (recorded at the bell)" -f $day, $tm, $endAt) }
  Write-So $so
}
if ($Cloud -and $push) { Set-Content "sell-off-push.txt" "1" }
if (Test-Path $log) { $all = Get-Content $log; if ($all.Count -gt 600) { $all | Select-Object -Last 600 | Set-Content $log } }
