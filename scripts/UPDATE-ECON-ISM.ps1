# UPDATE-ECON-ISM.ps1
# The ISM Manufacturing PMI, filled in by script (no tokens, no asking; the owner, 14 Nov 2026).
# Source: the ISM's own news releases on PR Newswire (https://www.prnewswire.com/news/institute-for-supply-management/), whose
# headline reads "Manufacturing PMI at 55.5%; October 2026 ISM Manufacturing PMI Report". A script can read that page.
# Adds the new month to manual-readings.csv when ISM publishes it (first business day of the month) and corrects a month if ISM changed it.

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  ISM: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
$name = "ISM Manufacturing PMI"
$months = @{ January = 1; February = 2; March = 3; April = 4; May = 5; June = 6; July = 7; August = 8; September = 9; October = 10; November = 11; December = 12 }
try {
  $html = (Invoke-WebRequest -UseBasicParsing 'https://www.prnewswire.com/news/institute-for-supply-management/' -Headers @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' } -TimeoutSec 60).Content
  $t = [regex]::Replace($html, '(?s)<script.*?</script>|<style.*?</style>', ' '); $t = [regex]::Replace($t, '<[^>]+>', ' '); $t = $t -replace '&nbsp;', ' ' -replace '&amp;', '&' -replace '&#39;', "'"; $t = [regex]::Replace($t, '\s+', ' ')
  $m = [regex]::Match($t, 'Manufacturing PMI\S{0,6} at ([0-9]+(?:\.[0-9]+)?)%?; (January|February|March|April|May|June|July|August|September|October|November|December) (\d{4}) ISM')
  if (-not $m.Success) { throw "The ISM Manufacturing PMI headline was not found on the page" }
  $val = [double]$m.Groups[1].Value; $date = '{0}-{1:00}' -f [int]$m.Groups[3].Value, $months[$m.Groups[2].Value]
  $link = [regex]::Match($html, 'href="(/news-releases/manufacturing-pmi-at-[^"]+)"').Groups[1].Value; $src = if ($link) { 'https://www.prnewswire.com' + $link } else { 'https://www.prnewswire.com/news/institute-for-supply-management/' }
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv)) { $rows.Add($x) }
  $hit = $rows | Where-Object { $_.ObservationDate -eq $date -and $_.Indicator -eq $name } | Select-Object -First 1
  $today = (Get-Date).ToString('yyyy-MM-dd'); $did = $null
  if ($hit) { if ([math]::Abs([double]$hit.Value - $val) -gt 0.0005) { $hit.Value = [string]$val; $hit.ReadOn = $today; $did = "corrected $date to $val" } }
  else { $rows.Add([pscustomobject]@{ ObservationDate = $date; Indicator = $name; Value = [string]$val; Unit = 'index'; Group = 'Manufacturing'; Source = 'ISM Manufacturing PMI report, read on PR Newswire'; SourceUrl = $src; ReadOn = $today; Note = 'Above 50 means growing' }); $did = "added $date = $val" }
  if ($did) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log $did }
  "UPDATE-ECON-ISM.ps1: Done. Latest $date = $val" + $(if ($did) { " ($did)" } else { " (no change)" })
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-ISM.ps1: FAILED: " + $_.Exception.Message }
