# UPDATE-ECON-APARTMENT.ps1
# Apartment (rental) vacancy for Dallas-Fort Worth, Houston, Austin and San Antonio, filled in by script (no tokens, no asking; the owner, 17 Nov 2026).
# Source: U.S. Census Bureau Housing Vacancy Survey, Table 4, https://www.census.gov/housing/hvs/data/rates/tab4_msa_26_rvr.xlsx (the "26" is the year).
# The sheet has one column per quarter of the year; a quarter's column fills in when Census publishes it. Adds a row for each quarter that has a value and is not yet
# in manual-readings.csv, copying the newest existing row of the indicator as the template. Writes nothing when nothing is new or the file could not be read.

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  APARTMENT: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$metros = [ordered]@{ 'Dallas-Fort Worth' = '^Dallas-Fort Worth'; 'Houston' = '^Houston'; 'Austin' = '^Austin'; 'San Antonio' = '^San Antonio' }
$qcols = [ordered]@{ C = 1; E = 4; G = 7; I = 10 }   # first month of each quarter, by the column holding its rate
$rows = [System.Collections.Generic.List[object]]::new(); foreach ($r in @(Import-Csv $csv)) { $rows.Add($r) }
$today = (Get-Date).ToString('yyyy-MM-dd'); $added = 0; $found = $false
try {
  foreach ($yr in (Get-Date).Year, ((Get-Date).Year - 1)) {
    $url = "https://www.census.gov/housing/hvs/data/rates/tab4_msa_{0}_rvr.xlsx" -f ($yr % 100)
    $f = Join-Path $env:TEMP ("hvs4_{0}.xlsx" -f $yr)
    try { Invoke-WebRequest -UseBasicParsing $url -Headers @{ 'User-Agent' = 'Mozilla/5.0' } -OutFile $f -TimeoutSec 60 } catch { continue }
    $found = $true
    $z = [IO.Compression.ZipFile]::OpenRead($f)
    try {
      $rd = { param($n) $e = $z.GetEntry($n); $sr = New-Object IO.StreamReader($e.Open()); $t = $sr.ReadToEnd(); $sr.Close(); $t }
      $x = & $rd 'xl/worksheets/sheet1.xml'; $ss = & $rd 'xl/sharedStrings.xml'
    } finally { $z.Dispose() }
    $S = @([regex]::Matches($ss, '(?s)<si>(.*?)</si>') | ForEach-Object { ([regex]::Matches($_.Groups[1].Value, '<t[^>]*>([^<]*)</t>') | ForEach-Object { $_.Groups[1].Value }) -join '' })
    foreach ($row in [regex]::Matches($x, '(?s)<row r="(\d+)".*?</row>')) {
      $cell = @{}
      foreach ($c in [regex]::Matches($row.Value, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(?:<f>.*?</f>)?<v>([^<]*)</v></c>)')) {
        $v = $c.Groups[3].Value; if ($v -ne '' -and $c.Groups[2].Value -match 't="s"') { $v = $S[[int]$v] }; $cell[$c.Groups[1].Value] = $v
      }
      $name = [string]$cell['B']
      foreach ($k in $metros.Keys) {
        if ($name -notmatch $metros[$k]) { continue }
        foreach ($col in $qcols.Keys) {
          $val = $cell[$col]; if ([string]::IsNullOrWhiteSpace($val)) { continue }
          $num = [math]::Round([double]$val, 1); $date = "{0}-{1:00}-01" -f $yr, $qcols[$col]
          $ind = "Apartment vacancy rate: $k"
          if ($rows | Where-Object { $_.ObservationDate -eq $date -and $_.Indicator -eq $ind }) { continue }
          $tpl = $rows | Where-Object { $_.Indicator -eq $ind } | Sort-Object ObservationDate | Select-Object -Last 1; if (-not $tpl) { continue }
          $n = $tpl.PsObject.Copy(); $n.ObservationDate = $date; $n.Value = [string]$num; $n.ReadOn = $today
          $n.Note = $tpl.Note -replace '2\d{3}-\d\d-01 is Q\d \d{4}', ("$date is Q{0} {1}" -f ([int](($qcols[$col] - 1) / 3) + 1), $yr)
          $rows.Add($n); $added++
        }
      }
    }
  }
  if (-not $found) { throw "The Census Table 4 file could not be downloaded" }
  if ($added -gt 0) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log "added $added rows" }
  "UPDATE-ECON-APARTMENT.ps1: Done. $added rows added."
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-APARTMENT.ps1: FAILED: " + $_.Exception.Message }
