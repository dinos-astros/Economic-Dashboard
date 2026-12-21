# UPDATE-ECON-WTI.ps1
# The WTI crude oil monthly average spot price, filled in by script (no tokens, no asking; the owner, 14 Nov 2026).
# Source: the U.S. Energy Information Administration's own monthly table for series RWTC (Cushing, OK WTI spot price FOB),
# which is the same monthly average FRED shows as WTISPLC. Checked against the rows already on the dashboard: Aug, Sep and Oct 2026 matched.
# Updates manual-readings.csv, which UPDATE-ECON-MONTHLY.ps1 turns into monthly.js.

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  WTI: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
$name = "WTI crude oil, monthly average spot price"
$url = 'https://www.eia.gov/dnav/pet/hist/LeafHandler.ashx?n=PET&s=RWTC&f=M'
# the monthly average changes once a month: with last month already on file there is nothing to ask for (21 Dec 2026, EIA refused repeated requests)
$lastMonth = (Get-Date).AddMonths(-1).ToString('yyyy-MM'); if (@(Import-Csv $csv | Where-Object { $_.Indicator -eq $name -and $_.ObservationDate -eq $lastMonth }).Count) { "UPDATE-ECON-WTI.ps1: Done. $lastMonth already on file."; exit 0 }
try {
  $html = (Invoke-WebRequest -UseBasicParsing $url -Headers @{ 'User-Agent' = 'Mozilla/5.0' } -TimeoutSec 60).Content
  $t = [regex]::Replace($html, '(?s)<script.*?</script>|<style.*?</style>', ' ')
  $t = [regex]::Replace($t, '<[^>]+>', ' '); $t = $t -replace '&nbsp;', ' '; $t = [regex]::Replace($t, '\s+', ' ')
  $thisYear = (Get-Date).Year
  $found = @{}
  foreach ($m in [regex]::Matches($t, '\b(20\d{2}) ((?:[\d.]+|NA|-)(?: (?:[\d.]+|NA|-)){0,11})(?= |$)')) {
    $y = [int]$m.Groups[1].Value; if ($y -lt $thisYear - 2 -or $y -gt $thisYear) { continue }
    $vals = $m.Groups[2].Value -split ' '
    for ($i = 0; $i -lt $vals.Count; $i++) { if ($vals[$i] -match '^\d+(\.\d+)?$') { $found[('{0}-{1:00}' -f $y, ($i + 1))] = [double]$vals[$i] } }
  }
  if ($found.Count -lt 12) { throw "Only $($found.Count) months found on the EIA page" }
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv)) { $rows.Add($x) }
  $oldest = ($rows | Where-Object { $_.Indicator -eq $name } | ForEach-Object { $_.ObservationDate } | Sort-Object | Select-Object -First 1)
  $changed = 0; $added = 0; $today = (Get-Date).ToString('yyyy-MM-dd')
  foreach ($k in ($found.Keys | Sort-Object)) {
    if ($oldest -and $k -lt $oldest) { continue }
    $hit = $rows | Where-Object { $_.ObservationDate -eq $k -and $_.Indicator -eq $name } | Select-Object -First 1
    if ($hit) { if ([math]::Abs([double]$hit.Value - $found[$k]) -gt 0.0005) { $hit.Value = $found[$k].ToString('0.000'); $hit.ReadOn = $today; $changed++ } }
    else { $rows.Add([pscustomobject]@{ ObservationDate = $k; Indicator = $name; Value = $found[$k].ToString('0.000'); Unit = '$/bbl'; Group = 'Energy'; Source = 'U.S. Energy Information Administration, Cushing OK WTI spot price FOB, monthly average (RWTC), the same series as FRED WTISPLC'; SourceUrl = $url; ReadOn = $today; Note = 'Monthly average of the daily WTI spot price' }); $added++ }
  }
  if ($changed -gt 0 -or $added -gt 0) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log "updated manual-readings.csv: $changed revised, $added added" }
  "UPDATE-ECON-WTI.ps1: Done. $changed revised, $added added, latest month $((($found.Keys | Sort-Object)[-1])) $($found[($found.Keys | Sort-Object)[-1]])."
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-WTI.ps1: FAILED: " + $_.Exception.Message }
