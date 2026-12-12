# UPDATE-ECON-GDP.ps1
# Real GDP growth (quarterly, annual rate), filled in by script (no tokens, no asking; the owner, 14 Nov 2026).
# Source: the Bureau of Economic Analysis's own GDP page (https://www.bea.gov/data/gdp/gross-domestic-product), which prints
# "GDP (Advance Estimate), 3rd Quarter 2026  Q3 2026 (Adv) +3.4%  Q2 2026 +2.2%". The newest quarter and the one before it are read, so a revision to the
# earlier quarter is picked up as well. Rows use the first day of the quarter as the date, like the existing rows.

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  GDP: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
try {
  $html = (Invoke-WebRequest -UseBasicParsing 'https://www.bea.gov/data/gdp/gross-domestic-product' -Headers @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' } -TimeoutSec 60).Content
  $t = [regex]::Replace($html, '(?s)<script.*?</script>|<style.*?</style>', ' '); $t = [regex]::Replace($t, '<[^>]+>', ' '); $t = $t -replace '&nbsp;', ' ' -replace '&amp;', '&'; $t = [regex]::Replace($t, '\s+', ' ')
  $m = [regex]::Match($t, 'Q([1-4]) (\d{4}) \((?:Adv|Advance|2nd|Second|3rd|Third)\) ([+-]?[\d.]+)% Q([1-4]) (\d{4}) ([+-]?[\d.]+)%')
  if (-not $m.Success) { throw "The BEA GDP line was not found" }
  $got = @( @{ q = [int]$m.Groups[1].Value; y = [int]$m.Groups[2].Value; v = [double]$m.Groups[3].Value }, @{ q = [int]$m.Groups[4].Value; y = [int]$m.Groups[5].Value; v = [double]$m.Groups[6].Value } )
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv)) { $rows.Add($x) }
  $name = ($rows | Where-Object { $_.Indicator -like 'Real GDP growth*' } | Select-Object -First 1).Indicator
  $today = (Get-Date).ToString('yyyy-MM-dd'); $did = @()
  foreach ($g in $got) {
    $date = '{0}-{1:00}-01' -f $g.y, (($g.q - 1) * 3 + 1)
    $hit = $rows | Where-Object { $_.Indicator -eq $name -and $_.ObservationDate -eq $date } | Select-Object -First 1
    if ($hit) { if ([math]::Abs([double]$hit.Value - $g.v) -gt 0.0005) { $hit.Value = [string]$g.v; $hit.ReadOn = $today; $did += "revised $date to $($g.v)" } }
    else {
      $tpl = $rows | Where-Object { $_.Indicator -eq $name } | Sort-Object ObservationDate | Select-Object -Last 1
      $n = $tpl.PsObject.Copy(); $n.ObservationDate = $date; $n.Value = [string]$g.v; $n.ReadOn = $today; $rows.Add($n); $did += "added $date = $($g.v)"
    }
  }
  if ($did.Count) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log ($did -join '; ') }
  "UPDATE-ECON-GDP.ps1: Done. " + $(if ($did.Count) { $did -join '; ' } else { 'no change' })
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-GDP.ps1: FAILED: " + $_.Exception.Message }
