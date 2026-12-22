# UPDATE-ECON-FREE.ps1
# Readings that used to be entered by the scheduled AI task (which uses tokens), now read by script (the owner, 24 November 2026: "script them so they stop using my tokens").
#   FRED, read with curl over HTTP/1.1 (PowerShell and HTTP/2 time out): initial jobless claims and 4 week average, Houston and Texas unemployment, PCE.
#   Conference Board releases on PR Newswire: Consumer Confidence, Expectations Index, Leading Economic Index.
# Not covered here: Baker Hughes rig counts (the site refuses scripts), S&P Global PMI (a PDF), broker vacancy reports.
# Writes manual-readings.csv, then rebuilds monthly.js only when something changed. Every failure prints FAILED.

$Out = "$env:ECON_OUT"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$csv = Join-Path $Out "manual-readings.csv"
$ua = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130 Safari/537.36' }
$today = (Get-Date).ToString("yyyy-MM-dd")
$rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv -Encoding UTF8)) { $rows.Add($x) }
$script:added = 0; $script:revised = 0

# add a reading, or update a revised value; a reading is built from the newest row of the same indicator
function Set-Reading($indicator, $date, $value, $note, $url) {
  $same = @($rows | Where-Object { $_.Indicator -eq $indicator })
  if ($same.Count -eq 0) { "UPDATE-ECON-FREE.ps1: FAILED no rows for $indicator to copy"; return }
  $hit = $same | Where-Object { $_.ObservationDate -eq $date } | Select-Object -First 1
  if ($hit) {
    if ($value -ne '' -and ([string]$hit.Value -ne '') -and ([double]$hit.Value -ne [double]$value)) { $hit.Value = [string]$value; $hit.ReadOn = $today; if ($note) { $hit.Note = $note }; $script:revised++; "revised: $indicator $date = $value" }
    return
  }
  $newest = $same | Sort-Object ObservationDate | Select-Object -Last 1
  if ($date -lt $newest.ObservationDate) { return }   # never fill old history
  $row = $newest.PSObject.Copy()
  $row.ObservationDate = $date; $row.Value = [string]$value; $row.ReadOn = $today
  if ($note) { $row.Note = $note }; if ($url) { $row.SourceUrl = $url }
  $rows.Add($row); $script:added++; "added: $indicator $date = $value"
}

# ---------- FRED ----------
$fred = @(
  @('ICSA', 'Initial jobless claims (weekly)', 'day', 'Seasonally adjusted. Advance figure, may be revised.'),
  @('IC4WSA', 'Initial jobless claims, 4-week average', 'day', 'Seasonally adjusted. Advance figure, may be revised.'),
  @('HOUS448UR', 'Houston unemployment rate (seasonally adjusted)', 'month', 'Seasonally adjusted. No figure was published for October 2025'),
  @('TXUR', 'Texas unemployment rate (%)', 'month', 'Seasonally adjusted. May be revised.'),
  @('PCE', 'Personal consumption expenditures (billions of dollars, annual rate)', 'month', '')
)
$from = (Get-Date).AddDays(-120).ToString("yyyy-MM-dd")
foreach ($s in $fred) {
  $o = @(& curl.exe -s -m 60 --http1.1 "https://fred.stlouisfed.org/graph/fredgraph.csv?id=$($s[0])&cosd=$from")
  if ($LASTEXITCODE -ne 0 -or $o.Count -lt 2 -or $o[0] -notmatch 'observation_date') { "UPDATE-ECON-FREE.ps1: FAILED FRED $($s[0]) did not answer"; continue }
  $obs = @($o | Select-Object -Skip 1 | Where-Object { $_ -match '^\d{4}-\d\d-\d\d,-?\d+(\.\d+)?$' } | Select-Object -Last 3)
  foreach ($l in $obs) { $p = $l.Split(','); $d = if ($s[2] -eq 'month') { $p[0].Substring(0, 7) } else { $p[0] }; Set-Reading $s[1] $d $p[1] $s[3] "https://fred.stlouisfed.org/series/$($s[0])" }
}

# ---------- Conference Board releases on PR Newswire ----------
function Get-Text($u) {
  $r = Invoke-WebRequest $u -UseBasicParsing -Headers $ua -TimeoutSec 60
  $h = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
  return ([System.Net.WebUtility]::HtmlDecode(($h -replace '(?s)<script.*?</script>', ' ' -replace '(?s)<style.*?</style>', ' ' -replace '<[^>]+>', ' ')) -replace '\s+', ' ')
}
$months = @{ January = 1; February = 2; March = 3; April = 4; May = 5; June = 6; July = 7; August = 8; September = 9; October = 10; November = 11; December = 12 }
function Release-Date($t) {
  $m = [regex]::Match($t, 'NEW YORK\s*,\s*([A-Z][a-z]{2})[a-z]*\.?\s+(\d{1,2}),\s+(20\d\d)')
  if (-not $m.Success) { return $null }
  $mn = @{ Jan = 1; Feb = 2; Mar = 3; Apr = 4; May = 5; Jun = 6; Jul = 7; Aug = 8; Sep = 9; Oct = 10; Nov = 11; Dec = 12 }[$m.Groups[1].Value]
  return (Get-Date -Year ([int]$m.Groups[3].Value) -Month $mn -Day ([int]$m.Groups[2].Value)).Date
}
function Newest($links) { return $links | Sort-Object { [long]([regex]::Match($_, '(\d+)\.html$').Groups[1].Value) } | Select-Object -Last 1 }
$fall = 'fell|declin|decreas|dropp|down|slip|retreat|plung|sank|eased'
try {
  $list = (Invoke-WebRequest 'https://www.prnewswire.com/news/the-conference-board/' -UseBasicParsing -Headers $ua -TimeoutSec 60).Content
  $all = @([regex]::Matches($list, 'href="(/news-releases/[^"]+\.html)"') | ForEach-Object { 'https://www.prnewswire.com' + $_.Groups[1].Value } | Sort-Object -Unique)
  $cci = Newest @($all | Where-Object { $_ -match '/us-consumer-confidence-' })
  $lei = Newest @($all | Where-Object { $_ -match 'leading-economic-index.*for-the-us-' })

  if ($cci) {
    try {
      $t = Get-Text $cci; $rd = Release-Date $t
      $c = [regex]::Match($t, 'Consumer Confidence Index\s*\S{0,3}\s+[A-Za-z ]+? by [\d.]+ points to (\d+\.\d) \(1985=100\) in (\w+), [A-Za-z ]+? from (\d+\.\d) in (\w+)')
      $e = [regex]::Match($t, 'The Expectations Index.{0,260}?([A-Za-z]+) (?:further |sharply |slightly )?by ([\d.]+) points to (\d+\.\d)')
      if (-not ($rd -and $c.Success -and $e.Success)) { throw "release wording not recognised: $cci" }
      $ym = "{0}-{1:00}" -f $rd.Year, $months[$c.Groups[2].Value]; $pm = (Get-Date -Year $rd.Year -Month $months[$c.Groups[2].Value] -Day 1).AddMonths(-1).ToString("yyyy-MM")
      $newC = [double]$c.Groups[1].Value; $prevC = [double]$c.Groups[3].Value; $newE = [double]$e.Groups[3].Value; $chg = [double]$e.Groups[2].Value
      $prevE = [math]::Round($(if ($e.Groups[1].Value -match $fall) { $newE + $chg } else { $newE - $chg }), 1)
      if ($newC -lt 20 -or $newC -gt 180 -or $newE -lt 20 -or $newE -gt 180) { throw "confidence values out of range" }
      $nm = $c.Groups[2].Value
      Set-Reading 'Conference Board Consumer Confidence' $pm $prevC "Revised in the $nm release" $null
      Set-Reading 'Conference Board Consumer Confidence' $ym $newC "Preliminary. From the $nm release" $cci
      Set-Reading 'Conference Board Expectations Index' $pm $prevE $null $null
      Set-Reading 'Conference Board Expectations Index' $ym $newE $null $cci
    } catch { "UPDATE-ECON-FREE.ps1: FAILED consumer confidence: " + $_.Exception.Message }
  } else { "UPDATE-ECON-FREE.ps1: FAILED no consumer confidence release on the list page" }

  if ($lei) {
    try {
      $t = Get-Text $lei; $rd = Release-Date $t
      $m = [regex]::Match($t, '\(LEI\) for the US [A-Za-z ]+?(?:by [\d.]+% )?in (\w+) (20\d\d) to (\d+\.\d)')
      if (-not ($rd -and $m.Success -and $months.ContainsKey($m.Groups[1].Value))) { throw "release wording not recognised: $lei" }
      $ym = "{0}-{1:00}" -f [int]$m.Groups[2].Value, $months[$m.Groups[1].Value]; $v = [double]$m.Groups[3].Value
      if ($v -lt 50 -or $v -gt 150) { throw "index out of range" }
      $mon = $m.Groups[1].Value
      Set-Reading 'Conference Board Leading Economic Index' $ym $v "Preliminary. From the $mon release" $lei
      Set-Reading 'Leading Economic Index, release date' $rd.ToString("yyyy-MM-dd") '' ("The release for the $mon figure") $lei
      $g = [regex]::Match($t, 'LEI (?:was )?([A-Za-z]+) (?:by )?([\d.]+)% between (\w+) and (\w+) (20\d\d)')
      if ($g.Success) { $six = [double]$g.Groups[2].Value; if ($g.Groups[1].Value -match $fall -or $g.Groups[1].Value -match 'contract') { $six = -$six }
        Set-Reading 'Leading Economic Index, six-month growth (yearly pace)' $ym ([math]::Round($six * 2, 1)) ("The release says the LEI $($g.Groups[1].Value) $($g.Groups[2].Value)% between $($g.Groups[3].Value) and $($g.Groups[4].Value) $($g.Groups[5].Value). Doubled here to a yearly pace") $lei }
      else { "UPDATE-ECON-FREE.ps1: FAILED LEI six month growth not found in the release" }
      $n = [regex]::Match($t, 'next release is scheduled for \w+day, (\w+) (\d{1,2}), (20\d\d)')
      if ($n.Success) { $nd = (Get-Date -Year ([int]$n.Groups[3].Value) -Month $months[$n.Groups[1].Value] -Day ([int]$n.Groups[2].Value)).ToString("yyyy-MM-dd"); Set-Reading 'Leading Economic Index, next release' $nd '' ("The release says the next one is scheduled for $($n.Groups[1].Value) $($n.Groups[2].Value), $($n.Groups[3].Value)") $lei }
      $df = @($rows | Where-Object { $_.Indicator -eq 'Leading Economic Index, six-month diffusion' -and $_.ObservationDate -eq $ym })
      if ($df.Count -eq 0) { "UPDATE-ECON-FREE.ps1: note: LEI six month diffusion for $ym is not in the release text, the by hand task still enters it" }
    } catch { "UPDATE-ECON-FREE.ps1: FAILED leading index: " + $_.Exception.Message }
  } else { "UPDATE-ECON-FREE.ps1: FAILED no leading index release on the list page" }
} catch { "UPDATE-ECON-FREE.ps1: FAILED Conference Board list page: " + $_.Exception.Message }

# ---------- save and rebuild only when something changed ----------
if (($script:added + $script:revised) -gt 0) {
  Copy-Item $csv (Join-Path $Out "manual-readings.before-free-update.csv") -Force
  $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $here "UPDATE-ECON-MONTHLY.ps1") | Select-Object -Last 1
}
"UPDATE-ECON-FREE.ps1: Done. $($script:added) added, $($script:revised) revised."
