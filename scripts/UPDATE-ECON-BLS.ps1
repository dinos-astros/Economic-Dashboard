# UPDATE-ECON-BLS.ps1
# Fills in, with no tokens and no asking, the monthly numbers that used to be typed into manual-readings.csv by hand
# from the Bureau of Labor Statistics: payrolls by sector (12 series), full-time and part-time workers, JOLTS job openings
# in construction and manufacturing, and the CPI-U (seasonally adjusted).
# One request to the BLS public API (it takes up to 25 series at once and needs no key). It updates a month's value when the BLS
# has revised it and adds new months; rows it did not touch keep their notes. the owner, 14 Nov 2026: "reduce token usage, automate and never ask me".
# Run once a day (the BLS keyless limit is 25 requests a day for everything on the dashboard).

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  BLS: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }

# series id, indicator name exactly as the dashboard knows it, unit, group, short source text, number of decimals
$series = @(
  @('CES2000000001','All employees, construction (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES5500000001','All employees, financial activities (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES0600000001','All employees, goods-producing (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES9000000001','All employees, government (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES5000000001','All employees, information (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES7000000001','All employees, leisure and hospitality (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES3000000001','All employees, manufacturing (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES1000000001','All employees, mining and logging (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES8000000001','All employees, other services (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES6500000001','All employees, private education and health services (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES6000000001','All employees, professional and business services (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('CES4000000001','All employees, trade, transportation and utilities (thousands)','thousands','Jobs','Current Employment Statistics, payrolls'),
  @('LNS12500000','Employed, usually work full time','thousands','Jobs','Current Population Survey'),
  @('LNS12600000','Employed, usually work part time','thousands','Jobs','Current Population Survey'),
  @('JTS230000000000000JOL','Job openings, construction (thousands)','thousands','Jobs','Job Openings and Labor Turnover Survey'),
  @('JTS300000000000000JOL','Job openings, manufacturing (thousands)','thousands','Jobs','Job Openings and Labor Turnover Survey'),
  @('CUSR0000SA0','CPI-U, all items, seasonally adjusted (index)','index','Consumers','Consumer Price Index')
)
# once a day, after the 7:30 AM Central releases (the owner, 24 Nov 2026)
$stamp = Join-Path $Out "bls-last.txt"
if ((Get-Date).TimeOfDay -lt [TimeSpan]"07:35") { "UPDATE-ECON-BLS.ps1: skipped, BLS is asked after 7:35 AM Central"; exit }
if ((Test-Path $stamp) -and ((Get-Content $stamp -Raw).Trim() -eq (Get-Date).ToString('yyyy-MM-dd'))) { "UPDATE-ECON-BLS.ps1: skipped, already asked today"; exit }
Set-Content $stamp (Get-Date).ToString('yyyy-MM-dd')
try {
  $now = Get-Date
  $body = @{ seriesid = @($series | ForEach-Object { $_[0] }); startyear = [string]($now.Year - 2); endyear = [string]$now.Year } | ConvertTo-Json
  $r = Invoke-RestMethod -Uri 'https://api.bls.gov/publicAPI/v2/timeseries/data/' -Method Post -ContentType 'application/json' -Body $body -TimeoutSec 90
  if ($r.status -ne 'REQUEST_SUCCEEDED') { throw ("BLS said: " + ($r.message -join ' | ')) }
  if (-not @($r.Results.series).Count -or -not @($r.Results.series[0].data).Count) { throw ("BLS returned no data: " + ($r.message -join ' | ')) }
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv)) { $rows.Add($x) }
  $oldest = @{}; $changed = 0; $added = 0; $today = $now.ToString('yyyy-MM-dd')
  foreach ($s in $r.Results.series) {
    $def = $series | Where-Object { $_[0] -eq $s.seriesID } | Select-Object -First 1; if (-not $def) { continue }
    foreach ($d in $s.data) {
      if ($d.period -notmatch '^M(0[1-9]|1[0-2])$') { continue }
      if ($d.value -eq '-' -or [string]::IsNullOrWhiteSpace($d.value)) { continue }
      $date = '{0}-{1}' -f $d.year, $d.period.Substring(1)
      $val = [string]([double]$d.value)
      # never add months older than the oldest one already on the dashboard for this indicator (keeps the file the same size)
      if (-not $oldest.ContainsKey($def[1])) { $oldest[$def[1]] = ($rows | Where-Object { $_.Indicator -eq $def[1] } | ForEach-Object { $_.ObservationDate } | Sort-Object | Select-Object -First 1) }
      if ($oldest[$def[1]] -and $date -lt $oldest[$def[1]]) { continue }
      $hit = $rows | Where-Object { $_.ObservationDate -eq $date -and $_.Indicator -eq $def[1] } | Select-Object -First 1
      if ($hit) {
        if ([double]$hit.Value -ne [double]$val) { $hit.Value = $val; $hit.ReadOn = $today; $changed++ }
      } else {
        $rows.Add([pscustomobject]@{ ObservationDate = $date; Indicator = $def[1]; Value = $val; Unit = $def[2]; Group = $def[3]; Source = ("Bureau of Labor Statistics, {0} ({1}), seasonally adjusted" -f $def[4], $def[0]); SourceUrl = ("https://data.bls.gov/timeseries/" + $def[0]); ReadOn = $today; Note = "Latest months are preliminary" }); $added++
      }
    }
  }
  if ($changed -gt 0 -or $added -gt 0) {
    $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
    Log ("updated manual-readings.csv: $changed values revised, $added months added")
  }
  "UPDATE-ECON-BLS.ps1: Done. $changed revised, $added added."
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-BLS.ps1: FAILED: " + $_.Exception.Message }
