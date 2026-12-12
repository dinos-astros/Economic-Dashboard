# UPDATE-ECON-FOMC.ps1
# The Fed rate decision, filled in by script (no tokens, no asking; the owner, 14 Nov 2026).
# Source: the Federal Reserve's own press release for the meeting (https://www.federalreserve.gov/newsevents/pressreleases/monetaryYYYYMMDDa.htm, YYYYMMDD = the second day of the meeting),
# and its meeting calendar (https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm) for the next meeting date.
# When a meeting row still says "Upcoming" and its day has passed, the decision is read, the row is changed (basis points and target range, no votes) and the next meeting is added as "Upcoming".

$Out = "$env:ECON_OUT"
$csv = Join-Path $Out "manual-readings.csv"
$log = Join-Path $Out "update-log.txt"
function Log($t) { Add-Content -Path $log -Value ("{0}  FOMC: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $t) }
$H = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' }
function Plain($u) { $w = Invoke-WebRequest -UseBasicParsing $u -Headers $H -TimeoutSec 60; $c = [Text.Encoding]::UTF8.GetString($w.RawContentStream.ToArray()) -replace '[‐-―]', '-';$c = [regex]::Replace($c, '(?s)<script.*?</script>|<style.*?</style>', ' '); $c = [regex]::Replace($c, '<[^>]+>', ' '); [regex]::Replace($c, '\s+', ' ') }
function Frac($s) { # "3-3/4" -> 3.75, "4" -> 4, "1/4" -> 0.25
  if ($s -match '^(\d+)-(\d+)/(\d+)$') { return [double]$Matches[1] + [double]$Matches[2] / [double]$Matches[3] }
  if ($s -match '^(\d+)/(\d+)$') { return [double]$Matches[1] / [double]$Matches[2] }
  return [double]$s
}
try {
  $rows = [System.Collections.Generic.List[object]]::new(); foreach ($x in @(Import-Csv $csv)) { $rows.Add($x) }
  $name = ($rows | Where-Object { $_.Indicator -like 'FOMC rate decision*' } | Select-Object -First 1).Indicator
  $now = Get-Date; $did = @()
  foreach ($r in @($rows | Where-Object { $_.Indicator -eq $name -and $_.Note -like 'Upcoming*' })) {
    $d = [datetime]$r.ObservationDate
    if ($now -lt $d.AddHours(15)) { continue }   # decision is 1:00 PM Central
    $u = 'https://www.federalreserve.gov/newsevents/pressreleases/monetary{0}a.htm' -f $d.ToString('yyyyMMdd')
    $t = Plain $u
    $m = [regex]::Match($t, 'decided to (maintain|raise|lower) the target range for the federal funds rate (?:by ([\d/\-]+) percentage points? )?(?:at|to) ([\d/\-]+) to ([\d/\-]+) percent')
    if (-not $m.Success) { throw "Decision text not found at $u" }
    $lo = Frac $m.Groups[3].Value; $hi = Frac $m.Groups[4].Value
    $bps = switch ($m.Groups[1].Value) { 'maintain' { 0 } 'raise' { [int]((Frac $m.Groups[2].Value) * 100) } 'lower' { -[int]((Frac $m.Groups[2].Value) * 100) } }
    $word = switch ($m.Groups[1].Value) { 'maintain' { 'Hold' } 'raise' { 'Hike' } 'lower' { 'Cut' } }
    $r.Value = [string]$bps; $r.Note = ('{0}. Target range {1:0.00}%-{2:0.00}%' -f $word, $lo, $hi); $r.ReadOn = $now.ToString('yyyy-MM-dd'); $r.SourceUrl = $u
    $did += "$($r.ObservationDate): $($r.Note)"
    # add the next meeting from the Fed's calendar when no later "Upcoming" row exists
    if (-not ($rows | Where-Object { $_.Indicator -eq $name -and $_.Note -like 'Upcoming*' -and $_.ObservationDate -gt $r.ObservationDate -and $_ -ne $r })) {
      $cal = Plain 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'
      $mon = @{ January = 1; February = 2; March = 3; April = 4; May = 5; June = 6; July = 7; August = 8; September = 9; October = 10; November = 11; December = 12 }
      $cands = @()
      foreach ($sec in [regex]::Matches($cal, '(20\d{2}) FOMC Meetings(.*?)(?=20\d{2} FOMC Meetings|Note:|Back to Top)')) {
        foreach ($mm in [regex]::Matches($sec.Groups[2].Value, '(January|February|March|April|May|June|July|August|September|October|November|December) (\d{1,2})(?:-(\d{1,2}))?(?!\d)')) {
          $day = if ($mm.Groups[3].Success) { [int]$mm.Groups[3].Value } else { [int]$mm.Groups[2].Value }
          $cands += (Get-Date -Year ([int]$sec.Groups[1].Value) -Month $mon[$mm.Groups[1].Value] -Day $day).Date
        }
      }
      $next = $cands | Where-Object { $_ -gt $d } | Sort-Object | Select-Object -First 1
      if ($next) { $n = $r.PsObject.Copy(); $n.ObservationDate = $next.ToString('yyyy-MM-dd'); $n.Value = ''; $n.Note = 'Upcoming. Target range TBD'; $n.SourceUrl = 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'; $n.ReadOn = $now.ToString('yyyy-MM-dd'); $rows.Add($n); $did += "added next meeting $($n.ObservationDate)" }
    }
  }
  if ($did.Count) { $rows | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8; Log ($did -join '; ') }
  "UPDATE-ECON-FOMC.ps1: Done. " + $(if ($did.Count) { $did -join '; ' } else { 'no change' })
} catch { Log ("FAILED: " + $_.Exception.Message); "UPDATE-ECON-FOMC.ps1: FAILED: " + $_.Exception.Message }

