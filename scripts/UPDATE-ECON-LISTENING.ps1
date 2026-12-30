# UPDATE-ECON-LISTENING.ps1
# Reads the public YouTube upload feeds (no key needed) and the podcast feeds and writes listening.js
# for the "Listening To" section of the dashboard. Takes a few seconds, so RUN-ECON-RELEASE.ps1 runs it every 5 minutes.
# Morning Filter pick = newest Morningstar upload tagged #TheMorningFilter that was posted on a Monday or is described as the new or final episode (21 Dec 2026; titles change).
# Eisman pick = newest "The Weekly Wrap" upload ONLY, never an interview episode (the owner, 16 Nov 2026 and again 21 Dec 2026).
# A show is NEVER removed. A run replaces a show's row only when it found a pick; when a lookup fails or finds no match,
# the row from the last run stays. the owner, 9 November 2026: "you don't remove them, you only update them", and nothing is removed after she has listened.

$Out = "$env:ECON_OUT"
$h = @{ 'User-Agent' = 'Mozilla/5.0' }
$tz = [TimeZoneInfo]::FindSystemTimeZoneById("Central Standard Time")

$shows = @(
  @{ show = "Monday Morning Filter (Morningstar)"; what = "Latest undervalued stocks list"; channel = "UChub1tZZuWn9YYHJZZYTbMg"; page = "https://www.youtube.com/@MorningstarInc/videos"; filter = $true },
  @{ show = "The Real Eisman Playbook (Steve Eisman)"; what = "Latest episode"; channel = "UCzQ2FFVe7m8yIgzXMZtlSjg"; page = "https://www.youtube.com/@RealEismanPlaybook/videos"; match = "The Weekly Wrap" },
  @{ show = "ARC Energy Research Institute podcast"; what = "Latest episode"; rss = "https://www.arcenergyinstitute.com/section/podcasts/feed/"; page = "https://www.arcenergyinstitute.com/section/podcasts/" },
  @{ show = "The Investor's Podcast (We Study Billionaires)"; what = "Latest episode"; rss = "https://feeds.megaphone.fm/PPLLC8974708240"; page = "https://podcasts.apple.com/us/podcast/the-investors-podcast-we-study-billionaires-the/id928933489" },
  @{ show = "Schwab: Trading a Smaller Account"; what = "Latest session"; channel = "UCRKoXeObvJ1BtjHFAMEaXFw"; page = "https://www.youtube.com/@TraderTalksWebcasts"; match = "Trading a Smaller Account"; classTime = $true; at = "11:00"; days = @('Monday','Wednesday'); playlist = "PL8a6s5nq1lPTl4QH-h71y1Z5KEePqtVgy"; dropnames = $true; newest = $true },
  @{ show = "Schwab: Trader Talk in Today's Market"; what = "Latest session"; channel = "UCRKoXeObvJ1BtjHFAMEaXFw"; page = "https://www.youtube.com/@TraderTalksWebcasts"; match = "Trader Talk in Today.s Market"; classTime = $true; at = "08:30"; days = @('Monday','Wednesday','Thursday','Friday'); playlist = "PL8a6s5nq1lPTJln9DTy76o6Zi10yMvcSj"; dropnames = $true; newest = $true }   # 15 Dec 2026, the owner: only these two Schwab classes on the page, the coach's name stays out of the title, no Schwab Coaching row
)

$clock = [Diagnostics.Stopwatch]::StartNew()   # 23 Dec 2026: the cloud job stops a script at 3 minutes and then nothing is written, so after 80 seconds each address gets one short try
function Invoke-WebRequest { param([string]$Uri, [switch]$UseBasicParsing, $Headers, [int]$TimeoutSec = 15) $e = $null; $tries = 4; if ($TimeoutSec -gt 15) { $TimeoutSec = 15 }; if ($clock.Elapsed.TotalSeconds -gt 45) { $tries = 1; $TimeoutSec = 8 }; for ($t = 1; $t -le $tries; $t++) { try { return (Microsoft.PowerShell.Utility\Invoke-WebRequest -Uri $Uri -UseBasicParsing -Headers $Headers -TimeoutSec $TimeoutSec) } catch { $e = $_; if ($t -lt $tries -and $clock.Elapsed.TotalSeconds -le 45) { Start-Sleep -Seconds (3 * $t) } else { break } } }; throw $e }   # 14 Dec 2026: retry 4 times, the owner wants ongoing failures minimized
# 30 Dec 2026: the channels list videos before they air (a class for tomorrow, a podcast premiere for next Monday) with 0 views. They are never picked.
# Where the cloud cannot read a video's own start time, a class shows the date in its title at the class time, else the class day it was posted for.
function Get-ClassSlot($s, [string]$title, [string]$publishedUtc) {
  $m = [regex]::Match($title, '\b(\d{1,2})-(\d{1,2})-(\d{2})\b')
  if ($m.Success) { try { return (New-Object DateTime (2000 + [int]$m.Groups[3].Value), ([int]$m.Groups[1].Value), ([int]$m.Groups[2].Value)).Add([TimeSpan]$s.at) } catch {} }
  $posted = [TimeZoneInfo]::ConvertTimeFromUtc([DateTimeOffset]::Parse($publishedUtc).UtcDateTime, $tz)
  $same = $posted.Date.Add([TimeSpan]$s.at)
  if (($s.days -contains [string]$same.DayOfWeek) -and $posted -ge $same) { return $same }
  foreach ($i in 0..7) { $slot = $posted.Date.AddDays($i).Add([TimeSpan]$s.at); if (($s.days -contains [string]$slot.DayOfWeek) -and $slot -ge $posted) { return $slot } }
}
function Set-RowTime($row, [datetime]$local) { $row.central = $local.ToString("yyyy-MM-dd HH:mm"); $row.published = [TimeZoneInfo]::ConvertTimeToUtc($local, $tz).ToString("yyyy-MM-ddTHH:mm:ssZ") }
$nowCentral = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $tz)
$items = @(); $failed = 0; $timed = @{}
foreach ($s in ($shows | Sort-Object { -not $_.rss })) {   # 28 Dec 2026: the two podcast feeds are read first, so slow YouTube calls cannot use up their time (the cloud job missed TIP872)
  try {
    if ($s.rss) {
      $rr = Invoke-WebRequest -UseBasicParsing $s.rss -Headers $h -TimeoutSec 30
      $rx = [xml]([Text.Encoding]::UTF8.GetString($rr.RawContentStream.ToArray()).TrimStart([char]0xFEFF))
      $it = $rx.rss.channel.item | Select-Object -First 1
      if ($it) { $utc = [DateTimeOffset]::Parse([string]$it.pubDate).UtcDateTime; $ct = [TimeZoneInfo]::ConvertTimeFromUtc($utc, $tz); $items += [ordered]@{ show = $s.show; what = $s.what; title = [string]$it.title; url = $(if ([string]$it.link) { [string]$it.link } else { $s.page }); page = $s.page; published = $utc.ToString("yyyy-MM-ddTHH:mm:ssZ"); central = $ct.ToString("yyyy-MM-dd HH:mm") } } else { $failed++ }
      continue
    }
    # read the channel's newest uploads and, when the show has one, its own class list (21 Dec 2026: the channel posts so many videos that a class can drop off the 15 newest)
    $feeds = @("channel_id=" + $s.channel); if ($s.playlist) { $feeds += "playlist_id=" + $s.playlist }
    $entries = @()
    foreach ($q in $feeds) {
      try {
        $resp = Invoke-WebRequest -UseBasicParsing ("https://www.youtube.com/feeds/videos.xml?" + $q) -Headers $h -TimeoutSec 30
        $ms = New-Object IO.MemoryStream; $resp.RawContentStream.Position = 0; $resp.RawContentStream.CopyTo($ms)
        $x = [xml]([Text.Encoding]::UTF8.GetString($ms.ToArray()).TrimStart([char]0xFEFF))
        $entries += @($x.feed.entry)
      } catch {}
    }
    $pick = $null
    foreach ($e in $entries) {
      $url = $e.link.href
      if ($url -match '/shorts/') { continue }
      if ([string]$e.group.community.statistics.views -eq '0') { continue }
      if ($s.match -and ($e.title -notmatch $s.match)) { continue }
      # Morning Filter episode: tagged #TheMorningFilter and either posted on a Monday (Central) or described as the new or final episode. The title is never used (21 Dec 2026: the episode had no date in its title and was missed).
      if ($s.filter) { $d = [string]$e.group.description; $day = [TimeZoneInfo]::ConvertTimeFromUtc([DateTimeOffset]::Parse($e.published).UtcDateTime, $tz).DayOfWeek; if ($d -notmatch '#TheMorningFilter' -or ($day -ne 'Monday' -and $d -notmatch '(new|final) episode of (The )?Morning Filter|(new|final) episode of The Morning Filter')) { continue } }
      if ($s.newest) { if (-not $pick -or [DateTimeOffset]::Parse($e.published) -gt [DateTimeOffset]::Parse($pick.published)) { $pick = $e }; continue }
      $pick = $e; break
    }
    # Schwab classes (21 Dec 2026, the owner: Smaller Account Mon and Wed 11 AM, Trader Talk Mon Wed Thu Fri 8:30 AM): show the time the class was on, not the time YouTube listed it, and only a class that has started
    $when = $null
    if ($s.classTime) {
      $cands = @($entries | Where-Object { $_.link.href -notmatch '/shorts/' -and [string]$_.group.community.statistics.views -ne '0' -and $_.title -match $s.match } | Sort-Object @{ e = { [DateTimeOffset]::Parse($_.published) } } -Descending | Group-Object { $_.link.href } | ForEach-Object { $_.Group[0] } | Select-Object -First 4)
      $best = $null; $quiet = 0
      foreach ($c in $cands) {
        if ($clock.Elapsed.TotalSeconds -gt 110) { break }
        try {
          $page = (Microsoft.PowerShell.Utility\Invoke-WebRequest -UseBasicParsing ([string]$c.link.href) -Headers $h -TimeoutSec 12).Content
          $st = [regex]::Match($page, '"startTimestamp":"([^"]+)"').Groups[1].Value
          if (-not $st) { continue }
          $at = [DateTimeOffset]::Parse($st)
          if ($at -le [DateTimeOffset]::Now -and (-not $when -or $at -gt $when)) { $best = $c; $when = $at }
        } catch { $quiet++; if ($quiet -ge 2) { break } }
      }
      if ($best) { $pick = $best; $timed[$s.show] = $true }
    }
    if ($pick) {
      $utc = if ($when) { $when.UtcDateTime } else { [DateTimeOffset]::Parse($pick.published).UtcDateTime }
      $ct = [TimeZoneInfo]::ConvertTimeFromUtc($utc, $tz)
      $items += [ordered]@{ show = $s.show; what = $s.what; title = $(if ($s.dropnames) { [string]($pick.title -replace '^(.*?)\s*\|\s*[A-Z][A-Za-z.]+ [A-Z][A-Za-z.]+( & [A-Z][A-Za-z.]+ [A-Z][A-Za-z.]+)*\s*\|\s*', '$1 | ') } else { [string]$pick.title }); url = [string]$pick.link.href; page = $s.page; published = $utc.ToString("yyyy-MM-ddTHH:mm:ssZ"); central = $ct.ToString("yyyy-MM-dd HH:mm") }
    } else { $failed++ }
  } catch { $failed++ }
}

# the rows from the last run, by show
$prev = @{}
try {
  $oldText = [IO.File]::ReadAllText((Join-Path $Out "listening.js"))
  $oj = ($oldText -replace '^\s*window\.LISTEN\s*=\s*', '' -replace ';\s*$', '') | ConvertFrom-Json
  foreach ($o in @($oj.items)) { $prev[[string]$o.show] = $o }
} catch {}

# a new pick replaces the row; no new pick keeps the old row
$final = @()
foreach ($s in $shows) {
  $name = $s.show
  $n = $null
  foreach ($c in $items) { if ($c.show -eq $name) { $n = $c; break } }
  $o = $null
  if ($prev.ContainsKey($name)) { $o = $prev[$name] }
  if ($s.classTime) {
    # the kept row gets its class date from its own title, so a wrong or future time cannot hold back a newer class
    if ($o -and ([string]$o.title -match '\b\d{1,2}-\d{1,2}-\d{2}\b')) { $slot = Get-ClassSlot $s ([string]$o.title) ([string]$o.published); if ($slot -le $nowCentral -and ([string]$o.central).Substring(0, 10) -ne $slot.ToString("yyyy-MM-dd")) { Set-RowTime $o $slot } }
    if ($n -and -not $timed[$name]) {
      if ($n.title -match '\b\d{1,2}-\d{1,2}-\d{2}\b') { $slot = Get-ClassSlot $s $n.title $n.published; if ($slot -le $nowCentral) { Set-RowTime $n $slot } else { $n = $null } }
      elseif ($o -and [string]$o.url -eq $n.url) { $n.published = [string]$o.published; $n.central = [string]$o.central }
      else { $slot = Get-ClassSlot $s $n.title $n.published; if ($slot -and $slot -le $nowCentral) { Set-RowTime $n $slot } else { $n = $null } }
    }
  }
  $oHeld = $o -and -not ($s.classTime -and ((Get-ClassSlot $s ([string]$o.title) ([string]$o.published)) -gt $nowCentral))
  if ($n -and $s.newest -and $oHeld -and [string]$o.url -ne $n.url -and [string]::CompareOrdinal([string]$o.published, $n.published) -gt 0) { $n = $null }
  # a podcast posted ahead of its Monday shows that Monday
  if ($n -and $s.filter) { $m = [regex]::Match($n.title, '(January|February|March|April|May|June|July|August|September|October|November|December) \d{1,2}, \d{4}'); if ($m.Success) { $air = [datetime]::Parse($m.Value, [Globalization.CultureInfo]::InvariantCulture).AddHours(8); if ($air -gt [datetime]$n.central -and $air -le $nowCentral) { Set-RowTime $n $air } } }
  if ($n) { $final += $n }
  elseif ($prev.ContainsKey($name)) {
    $o = $prev[$name]
    $final += [ordered]@{ show = [string]$o.show; what = [string]$o.what; title = $(if ($s.dropnames) { [string]([string]$o.title -replace '^(.*?)\s*\|\s*[A-Z][A-Za-z.]+ [A-Z][A-Za-z.]+( & [A-Z][A-Za-z.]+ [A-Z][A-Za-z.]+)*\s*\|\s*', '$1 | ') } else { [string]$o.title }); url = [string]$o.url; page = [string]$o.page; published = [string]$o.published; central = [string]$o.central }
  }
}

# a class that has dropped off both lists keeps its row, so read its start time from its own video (21 Dec 2026)
foreach ($row in $final) {
  $s = $shows | Where-Object { $_.show -eq $row.show } | Select-Object -First 1
  if (-not $s.classTime -or $timed[$row.show] -or $clock.Elapsed.TotalSeconds -gt 140) { continue }
  try {
    $st = [regex]::Match((Microsoft.PowerShell.Utility\Invoke-WebRequest -UseBasicParsing $row.url -Headers $h -TimeoutSec 12).Content, '"startTimestamp":"([^"]+)"').Groups[1].Value
    if ($st -and [DateTimeOffset]::Parse($st) -le [DateTimeOffset]::Now) { $u = [DateTimeOffset]::Parse($st).UtcDateTime; $row.published = $u.ToString("yyyy-MM-ddTHH:mm:ssZ"); $row.central = [TimeZoneInfo]::ConvertTimeFromUtc($u, $tz).ToString("yyyy-MM-dd HH:mm") }
  } catch {}
}
if ($final.Count -gt 0) {
  $json = ([ordered]@{ generated = (Get-Date).ToString("yyyy-MM-dd HH:mm"); items = $final } | ConvertTo-Json -Depth 5 -Compress)
  [IO.File]::WriteAllText((Join-Path $Out "listening.js"), "window.LISTEN = " + $json + ";", (New-Object Text.UTF8Encoding($false)))
}
"UPDATE-ECON-LISTENING.ps1: Done. Shows found now: $($items.Count) of $($shows.Count). Rows kept on the page: $($final.Count). Failed: $failed."
if ($failed -gt 0) { $missed = @($shows | Where-Object { $n = $_.show; -not ($items | Where-Object { $_.show -eq $n }) } | ForEach-Object { $_.show }); "UPDATE-ECON-LISTENING.ps1: FAILED to read $failed of $($shows.Count) shows (kept the reading): " + ($missed -join "; ") }
