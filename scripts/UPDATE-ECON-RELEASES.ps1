# UPDATE-ECON-RELEASES.ps1
# Fills the Economic Calendar (releases.js) by script. No tokens.
# Sources: the Federal Reserve Bank of New York national economic calendar (BLS blocks scripts; its times are Eastern) and S&P Global's standard PMI schedule.
# Entries a source does not cover (Leading Index, FOMC) are kept as they are.
# Fail safe: if a source does not answer, the old entries stay and the log says FAILED.
param([string]$Dir = "$env:ECON_OUT")

$file = Join-Path $Dir "releases.js"
$log  = Join-Path $Dir "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  RELEASES: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t); Write-Output $t }
$ua = "Mozilla/5.0"

$census = "https://www.census.gov/retail/marts/www/marts_current.pdf"
$ism = "https://www.prnewswire.com/news/institute-for-supply-management/"
$bea = "https://www.bea.gov/data/income-saving/personal-income"
$mich = "https://www.sca.isr.umich.edu/"
# source name pattern, name on the page, source label, link
$map = @(
  @('^Consumer Price Index', 'CPI (consumer prices)', 'BLS', 'https://www.bls.gov/news.release/cpi.htm'),
  @('^Producer Price Index', 'PPI (producer prices)', 'BLS', 'https://www.bls.gov/news.release/ppi.nr0.htm'),
  @('^Employment Situation', 'Jobs report (payrolls, unemployment)', 'BLS', 'https://www.bls.gov/news.release/empsit.nr0.htm'),
  @('^JOLTS', 'JOLTS job openings', 'BLS', 'https://www.bls.gov/news.release/jolts.htm'),
  @('^Initial Claims', 'Jobless claims (weekly, Thursdays)', 'FRED', 'https://www.dol.gov/ui/data.pdf'),
  @('^Advance Retail Sales', 'Retail sales', 'Census', $census),
  @('^New Residential Construction', 'Housing starts and permits', 'Census', 'https://www.census.gov/construction/nrc/pdf/newresconst.pdf'),
  @('^Michigan.*Preliminary', 'Michigan consumer sentiment (preliminary)', 'University of Michigan', $mich),
  @('^Michigan.*Final', 'Michigan consumer sentiment (final)', 'University of Michigan', $mich),
  @('^Consumer Confidence', 'Conference Board Consumer Confidence', 'Conference Board', 'https://www.conference-board.org/topics/consumer-confidence'),
  @('^Gross Domestic Product', 'GDP', 'BEA', 'https://www.bea.gov/data/gdp/gross-domestic-product'),
  @('^Personal Income', 'PCE (personal spending)', 'BEA', $bea),
  @('^ISM Manufacturing', 'ISM Manufacturing PMI', 'ISM', $ism),
  @('^ISM (Non-Manufacturing|Services)', 'ISM Services PMI', 'ISM', $ism)
)
function Entry($date, $at, $name, $src, $url) { [pscustomobject]@{ date = $date; at = $at; name = $name; line = ('  {{ date: "{0}", at: "{1}", ok: true,  name: "{2}", src: "{3}", url: "{4}" }}' -f $date, $at, $name, $src, $url) } }

try {
  $text = [IO.File]::ReadAllText($file, [Text.Encoding]::UTF8)
  $lines = $text -split "`r?`n"
  $head = $lines | Where-Object { $_ -notmatch '^\s*\{ date:' -and $_ -notmatch '^\];' -and $_ -ne "" }
  $items = @($lines | Where-Object { $_ -match '^\s*\{ date:' } | ForEach-Object {
      [pscustomobject]@{ date = [regex]::Match($_, 'date: "([^"]+)"').Groups[1].Value; at = [regex]::Match($_, 'at: "([^"]+)"').Groups[1].Value
        name = [regex]::Match($_, 'name: "([^"]+)"').Groups[1].Value; line = $_.TrimEnd().TrimEnd(',') } })

  $first = Get-Date -Day 1
  foreach ($k in 0..2) {
    $mon = $first.AddMonths($k); $ym = $mon.ToString("yyyy-MM")
    $page = "https://www.newyorkfed.org/research/calendars/i-{0}.html" -f $mon.ToString("MMMyy", [Globalization.CultureInfo]::InvariantCulture).ToLower()
    $found = @()
    try {
      $h = (Invoke-WebRequest -UseBasicParsing $page -UserAgent $ua -TimeoutSec 60).Content
      foreach ($cell in [regex]::Matches($h, '(?s)<td[^>]*class="somatdR[^"]*"[^>]*>(.*?)</td>')) {
        $t = $cell.Groups[1].Value
        $d = [regex]::Match($t, '<div>\s*(\d{1,2})\b').Groups[1].Value
        if (-not $d) { continue }
        foreach ($m in [regex]::Matches($t, '(?s)<a href="[^"]*"[^>]*>(.*?)</a>.{0,160}?\((\d{1,2}):(\d{2})\)')) {
          $n = ($m.Groups[1].Value -replace '<[^>]+>', '' -replace '\s+', ' ').Trim()
          foreach ($r in $map) { if ($n -match $r[0]) { $found += Entry ("{0}-{1:D2}" -f $ym, [int]$d) ("{0:D2}:{1}" -f ([int]$m.Groups[2].Value - 1), $m.Groups[3].Value) $r[1] $r[2] $r[3]; break } }
        }
      }
    } catch { Log "FAILED: New York Fed $ym $($_.Exception.Message)" }
    if ($found.Count -ge 8) {
      $names = $map | ForEach-Object { $_[1] }
      $items = @($items | Where-Object { -not ($_.date.StartsWith($ym) -and ($names -contains $_.name -or $_.name -like 'GDP*')) }) + $found
      Log "$ym : $($found.Count) reports from the New York Fed"
    } else { Log "$ym : New York Fed has not posted it yet, entries kept" }
  }

  # S&P Global blocks scripts, so its published standard schedule is used: manufacturing on the first working day, services on the third.
  # (The flash date has no rule. It stays as typed.)
  function Nth($y, $mo, $dow, $n) { $d = Get-Date -Year $y -Month $mo -Day 1; while ($d.DayOfWeek -ne $dow) { $d = $d.AddDays(1) }; $d.AddDays(7 * ($n - 1)).Date }
  function Holiday($d) {
    foreach ($f in '01-01', '06-19', '07-04', '12-25') { $h = [datetime]"$($d.Year)-$f"; if ($h.DayOfWeek -eq 'Saturday') { $h = $h.AddDays(-1) } elseif ($h.DayOfWeek -eq 'Sunday') { $h = $h.AddDays(1) }; if ($d.Date -eq $h) { return $true } }
    $last = (Get-Date -Year $d.Year -Month 5 -Day 31).Date; while ($last.DayOfWeek -ne 'Monday') { $last = $last.AddDays(-1) }
    @((Nth $d.Year 1 'Monday' 3), (Nth $d.Year 2 'Monday' 3), $last, (Nth $d.Year 9 'Monday' 1), (Nth $d.Year 11 'Thursday' 4)) -contains $d.Date
  }
  foreach ($k in 0..2) {
    $d = $first.AddMonths($k).Date; $n = 0
    while ($n -lt 3) {
      if ($d.DayOfWeek -ne 'Saturday' -and $d.DayOfWeek -ne 'Sunday' -and -not (Holiday $d)) {
        $n++
        if ($n -ne 2) {
          $label = if ($n -eq 1) { "S&P Global US Manufacturing PMI" } else { "S&P Global US Services PMI" }
          $ym = $d.ToString("yyyy-MM")
          $items = @($items | Where-Object { -not ($_.date.StartsWith($ym) -and $_.name -eq $label) }) + (Entry $d.ToString("yyyy-MM-dd") "08:45" $label "S&P Global" "https://www.pmi.spglobal.com/Public/Release/PressReleases")
        }
      }
      $d = $d.AddDays(1)
    }
  }

  # ---- Sources that publish whole months or the whole year ahead (added 12 Dec 2026: the owner saw the calendar stop on 15 January because the New York Fed had not posted January) ----
  # BEA's own calendar file gives GDP and Personal Income and Outlays (PCE). The Census Bureau's own list gives retail sales and housing starts. Times are converted to Central.
  # Jobless claims come out every Thursday at 8:30 AM Eastern (7:30 Central), a Wednesday when Thursday is a holiday. Conference Board Consumer Confidence comes out the last Tuesday of the month at 10:00 AM Eastern (9:00 Central), which fills only a month no other source has covered.
  $cen = [TimeZoneInfo]::FindSystemTimeZoneById("Central Standard Time")
  $todayS = (Get-Date).ToString("yyyy-MM-dd")
  $extra = @()
  try {
    $icsRaw = (Invoke-WebRequest -UseBasicParsing "https://www.bea.gov/news/schedule/ics/online-calendar-subscription.ics" -UserAgent $ua -TimeoutSec 60).Content
    if ($icsRaw -is [byte[]]) { $icsRaw = [Text.Encoding]::UTF8.GetString($icsRaw) }
    $icsRaw = $icsRaw -replace "\r?\n[ \t]", ''
    $nBea = 0
    foreach ($ev in [regex]::Matches($icsRaw, '(?s)BEGIN:VEVENT(.*?)END:VEVENT')) {
      $b = $ev.Groups[1].Value
      $sm = [regex]::Match($b, 'SUMMARY:([^\r\n]*)').Groups[1].Value
      $ds = [regex]::Match($b, 'DTSTART:(\d{8}T\d{6})Z').Groups[1].Value
      if (-not $ds) { continue }
      $nm = $null; $url = $null
      if ($sm -match '^GDP \((Advance|Second|Third) Estimate\)') { $nm = 'GDP'; $url = 'https://www.bea.gov/data/gdp/gross-domestic-product' }
      elseif ($sm -match '^Personal Income and Outlays') { $nm = 'PCE (personal spending)'; $url = $bea }
      if (-not $nm) { continue }
      $c = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::ParseExact($ds, 'yyyyMMddTHHmmss', $null), $cen)
      if ($c.ToString("yyyy-MM-dd") -lt $todayS) { continue }
      $extra += Entry $c.ToString("yyyy-MM-dd") $c.ToString("HH:mm") $nm 'BEA' $url; $nBea++
    }
    Log "BEA calendar: $nBea GDP and PCE dates from today on"
  } catch { Log "FAILED: BEA calendar $($_.Exception.Message)" }
  try {
    $cenH = (Invoke-WebRequest -UseBasicParsing "https://www.census.gov/economic-indicators/calendar-listview.html" -UserAgent $ua -TimeoutSec 90).Content
    $nCen = 0
    foreach ($m in [regex]::Matches($cenH, '(?s)<a href="[^"]*">([^<]+)</a></td>\s*<td sorttable_customkey="(\d{12})">')) {
      $t = ($m.Groups[1].Value -replace '\s+', ' ').Trim(); $k = $m.Groups[2].Value
      $nm = $null; $url = $null
      if ($t -like 'Advance Monthly Sales for Retail*') { $nm = 'Retail sales'; $url = $census }
      elseif ($t -like 'New Residential Construction*') { $nm = 'Housing starts and permits'; $url = 'https://www.census.gov/construction/nrc/pdf/newresconst.pdf' }
      if (-not $nm) { continue }
      $et = [datetime]::ParseExact($k, 'yyyyMMddHHmm', $null).AddHours(-1)   # Eastern to Central
      if ($et.ToString("yyyy-MM-dd") -lt $todayS) { continue }
      $extra += Entry $et.ToString("yyyy-MM-dd") $et.ToString("HH:mm") $nm 'Census' $url; $nCen++
    }
    Log "Census calendar: $nCen retail sales and housing starts dates from today on"
  } catch { Log "FAILED: Census calendar $($_.Exception.Message)" }
  # a month a source covered replaces what was typed for that report in that month
  foreach ($g in ($extra | Group-Object { $_.name + '|' + $_.date.Substring(0, 7) })) {
    $nm = $g.Group[0].name; $ymx = $g.Group[0].date.Substring(0, 7)
    $items = @($items | Where-Object { -not ($_.date.StartsWith($ymx) -and $_.name -eq $nm -and $_.date -ge $todayS) }) + @($g.Group)
  }
  # jobless claims by the weekly rule, for the next 90 days, only on days that have none
  $claims = 'Jobless claims (weekly, Thursdays)'
  foreach ($k in 0..90) {
    $d = (Get-Date).Date.AddDays($k)
    if ($d.DayOfWeek -ne 'Thursday') { continue }
    # 23 Dec 2026: the Labor Department also released on Wednesday when Thursday was Christmas Eve, so the Thursday entry is moved, not doubled
    $moved = (Holiday $d) -or ($d.Month -eq 12 -and $d.Day -eq 24)
    $rd = if ($moved) { $d.AddDays(-1) } else { $d }
    if ($moved) { $items = @($items | Where-Object { -not ($_.name -eq $claims -and $_.date -eq $d.ToString("yyyy-MM-dd")) }) }
    $rs = $rd.ToString("yyyy-MM-dd")
    if (-not ($items | Where-Object { $_.name -eq $claims -and $_.date -eq $rs })) { $items = @($items) + (Entry $rs "07:30" $claims 'FRED' 'https://www.dol.gov/ui/data.pdf') }
  }
  # Consumer Confidence: the last Tuesday, only for a month with no entry
  foreach ($k in 0..2) {
    $mo = $first.AddMonths($k); $ymc = $mo.ToString("yyyy-MM")
    if ($items | Where-Object { $_.name -eq 'Conference Board Consumer Confidence' -and $_.date.StartsWith($ymc) }) { continue }
    $ld = (Get-Date -Year $mo.Year -Month $mo.Month -Day 1).Date.AddMonths(1).AddDays(-1); while ($ld.DayOfWeek -ne 'Tuesday') { $ld = $ld.AddDays(-1) }
    if ($ld.ToString("yyyy-MM-dd") -ge $todayS) { $items = @($items) + (Entry $ld.ToString("yyyy-MM-dd") "09:00" 'Conference Board Consumer Confidence' 'Conference Board' 'https://www.conference-board.org/topics/consumer-confidence') }
  }

  # Michigan's own site names its next release (added 21 Dec 2026: the calendar had no January date and the check failed)
  try {
    $mp = (Invoke-WebRequest -UseBasicParsing $mich -UserAgent $ua -TimeoutSec 60).Content
    $mt = ([regex]::Replace($mp, '<[^>]+>', ' ')) -replace '&nbsp;', ' ' -replace '\s+', ' '
    $nx = [regex]::Match($mt, 'Next data release:\s*\w+,\s*(\w+ \d{1,2}, \d{4}) for (Preliminary|Final)')
    if (-not $nx.Success) { Log "FAILED: Michigan next release date not found on its page" }
    else {
      $md = [datetime]::Parse($nx.Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture).ToString("yyyy-MM-dd")
      $mn = "Michigan consumer sentiment ($($nx.Groups[2].Value.ToLower()))"
      $items = @($items | Where-Object { -not ($_.name -eq $mn -and $_.date.StartsWith($md.Substring(0, 7))) }) + (Entry $md "09:00" $mn 'University of Michigan' $mich)
    }
  } catch { Log "FAILED: Michigan page $($_.Exception.Message)" }

  # the Conference Board release names its next date; UPDATE-ECON-FREE.ps1 stores it in manual-readings.csv (21 Dec 2026)
  $nl = @(Import-Csv (Join-Path (Split-Path $file) "manual-readings.csv") -ErrorAction SilentlyContinue | Where-Object { $_.Indicator -eq "Leading Economic Index, next release" } | Sort-Object ObservationDate | Select-Object -Last 1)
  if ($nl.Count -and $nl[0].ObservationDate -ge $todayS) { $ln = "Conference Board Leading Economic Index"; $items = @($items | Where-Object { -not ($_.name -eq $ln -and $_.date.StartsWith($nl[0].ObservationDate.Substring(0, 7))) }) + (Entry $nl[0].ObservationDate "09:00" $ln "Conference Board" "https://www.conference-board.org/topics/us-leading-indicators") }

  # Fed rate decisions from the Federal Reserve's own meeting calendar (added 28 Dec 2026: they were typed by hand and 27 Jan was missing). The decision is the second day at 2 PM Eastern, 1 PM Central.
  try {
    $fp = (Invoke-WebRequest -UseBasicParsing "https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm" -UserAgent $ua -TimeoutSec 60).Content
    $ft = ([regex]::Replace($fp, '<[^>]+>', ' ')) -replace '\s+', ' '
    $nFed = 0
    foreach ($yr in (Get-Date).Year, ((Get-Date).Year + 1)) {
      $sec = [regex]::Match($ft, "$yr FOMC Meetings(.*?)(\d{4} FOMC Meetings|Note:|Last Update|$)").Groups[1].Value
      foreach ($m in [regex]::Matches($sec, '\b(January|February|March|April|May|June|July|August|September|October|November|December) (\d{1,2})-(\d{1,2})\b')) {
        $md = [datetime]::ParseExact("$($m.Groups[1].Value) $($m.Groups[3].Value) $yr", 'MMMM d yyyy', [Globalization.CultureInfo]::InvariantCulture)
        if ($md.Date -lt (Get-Date).Date -or $md -gt (Get-Date).AddDays(100)) { continue }
        $ds = $md.ToString("yyyy-MM-dd")
        $label = "Fed rate decision (FOMC, {0} {1}-{2})" -f $md.ToString('MMM', [Globalization.CultureInfo]::InvariantCulture), $m.Groups[2].Value, $m.Groups[3].Value
        $items = @($items | Where-Object { -not ($_.name -like 'Fed rate decision*' -and $_.date -eq $ds) }) + (Entry $ds "13:00" $label "Federal Reserve" "https://www.federalreserve.gov/newsevents/pressreleases.htm"); $nFed++
      }
    }
    Log "Federal Reserve calendar: $nFed rate decisions in the next 100 days"
    if ($nFed -eq 0) { Log "FAILED: no Fed rate decision read from the Federal Reserve calendar" }
  } catch { Log "FAILED: Federal Reserve calendar $($_.Exception.Message)" }

  $items = @($items | Sort-Object date, at, name)
  $out=($head -join "`r`n") + "`r`n" + (($items | ForEach-Object { $_.line }) -join ",`r`n") + "`r`n];`r`n"
  [IO.File]::WriteAllText($file, $out, (New-Object Text.UTF8Encoding $true))

  # the check she asked for: the main reports must be on the calendar for the next 45 days
  $today = (Get-Date).ToString("yyyy-MM-dd"); $end = (Get-Date).AddDays(45).ToString("yyyy-MM-dd")
  # widened 12 Dec 2026 (the owner lost money when the calendar ran out, and the January gap after the 15th passed the old three-report check):
  # every main report must have a date in the next 45 days, and the ones whose dates are not published far ahead (Michigan, Leading Index) must have one in the next 21 days.
  foreach ($need in 'CPI (consumer prices)', 'PPI (producer prices)', 'Jobs report (payrolls, unemployment)', 'JOLTS job openings', 'Retail sales', 'Housing starts and permits', 'GDP', 'PCE (personal spending)', 'Conference Board Consumer Confidence', 'ISM Manufacturing PMI', 'ISM Services PMI', 'Jobless claims (weekly, Thursdays)', 'Conference Board Leading Economic Index') {
    if (-not ($items | Where-Object { $_.name -eq $need -and $_.date -ge $today -and $_.date -le $end })) { Log "FAILED: no $need on the calendar in the next 45 days" }
  }
  $end21 = (Get-Date).AddDays(21).ToString("yyyy-MM-dd")
  foreach ($need in 'Michigan consumer sentiment') {
    if (-not ($items | Where-Object { $_.name -like "$need*" -and $_.date -ge $today -and $_.date -le $end21 })) { Log "FAILED: no $need on the calendar in the next 21 days" }
  }
  # the last day on the calendar must be far enough ahead
  $lastDay = ($items | Sort-Object date | Select-Object -Last 1).date
  if ($lastDay -lt (Get-Date).AddDays(30).ToString("yyyy-MM-dd")) { Log "FAILED: the calendar ends $lastDay, less than 30 days ahead" }
  Log "Done. $($items.Count) entries."
} catch { Log "FAILED: $($_.Exception.Message)" }
