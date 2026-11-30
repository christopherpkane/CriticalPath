# Load the drafts into Outlook.
#
# The tracker writes one .eml per trade partner, from either card on Send Schedule: a
# schedule with the calendar in it, or a message of your own with no picture at all.
# Each is finished and addressed, and opening thirty of them by hand is the tedious
# part. This hands the folder to Outlook in one go.
#
# WHY IT DOES NOT JUST OPEN THEM: Outlook's OpenSharedItem, the obvious call, officially
# reads .ics, .vcf and .msg files only. It happens to read .eml on some builds and answers
# "Invalid path or URL" on others, which is what happened here. So this reads the file
# itself and hands Outlook the parts - the address, the subject, the HTML, and the
# calendar picture with the id the HTML points at - and lets Outlook build the draft.
#
# If that route fails it falls back to letting Windows open the file in Outlook and
# catching the window that appears. It says which route worked.
#
# It does the FIRST one on its own and stops, so you can look before the other 28 follow.
# Nothing is sent unless you choose to send and then confirm. Nothing is ever deleted:
# the .eml files are left exactly as they are, so a failed run costs nothing.

$ErrorActionPreference = 'Stop'

function Say($t, $c = 'Gray') { Write-Host $t -ForegroundColor $c }
function Line { Write-Host ('-' * 66) -ForegroundColor DarkGray }

# ------------------------------------------------------------------ reading an .eml
function Decode-Header([string]$v) {
    if ($v -match '^\s*=\?[Uu][Tt][Ff]-8\?[Bb]\?(.+)\?=\s*$') {
        try { return [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Matches[1])) } catch { }
    }
    return $v
}

# A part's bytes are written in one of a few ways, and the header beside it says which.
# Everything this tracker writes is base64; the rest is here so an email from anywhere
# else does not fall over.
function Decode-Body([string]$body, [string]$enc) {
    $e = ('' + $enc).Trim().ToLower()
    if ($e -eq 'base64') {
        $clean = $body -replace '\s', ''
        if ($clean -eq '') { return '' }
        return [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($clean))
    }
    if ($e -eq 'quoted-printable') {
        $joined = [regex]::Replace($body, "=\r?\n", '')
        $bytes = New-Object 'System.Collections.Generic.List[byte]'
        for ($i = 0; $i -lt $joined.Length; $i++) {
            if ($joined[$i] -eq '=' -and $i + 2 -lt $joined.Length) {
                try { $bytes.Add([Convert]::ToByte($joined.Substring($i + 1, 2), 16)); $i += 2; continue } catch { }
            }
            $bytes.Add([byte][char]$joined[$i])
        }
        return [Text.Encoding]::UTF8.GetString($bytes.ToArray())
    }
    return $body          # 7bit, 8bit, binary, or nothing said at all
}

function Parse-Eml([string]$path) {
    $raw = [IO.File]::ReadAllText($path, [Text.Encoding]::ASCII)
    $split = $raw -split "`r`n`r`n", 2
    if ($split.Count -lt 2) { throw "no blank line after the headers - is this an email file?" }

    $head = @{}
    foreach ($line in ($split[0] -split "`r`n")) {
        if ($line -match '^([A-Za-z-]+):\s*(.*)$') { $head[$Matches[1].ToLower()] = $Matches[2] }
    }
    $ct = $head['content-type']
    if (-not $ct) { throw "no Content-Type header" }

    $out = [pscustomobject]@{ To = $head['to']; Subject = (Decode-Header $head['subject'])
                              Html = ''; Text = ''; Images = @() }

    $bnd = $null
    if ($ct -match 'boundary="([^"]+)"') { $bnd = $Matches[1] }
    elseif ($ct -match 'boundary=([^;\s]+)') { $bnd = $Matches[1] }

    # A message with nothing but words in it - which is every Custom Message - has no
    # picture to carry, so it has no parts and no boundary. The headers at the top
    # describe the whole body and that is the end of it. Insisting on a boundary here
    # is what threw "not a multipart message" and refused 33 perfectly good messages.
    if (-not $bnd) {
        $one = Decode-Body $split[1] $head['content-transfer-encoding']
        if ($ct -match 'text/plain') { $out.Text = $one } else { $out.Html = $one }
        if (-not $out.To) { throw "no To: address in the file" }
        if (-not $out.Html -and -not $out.Text) { throw "no message body could be read" }
        return $out
    }

    foreach ($chunk in ($split[1] -split [regex]::Escape("--$bnd"))) {
        $c = $chunk.TrimStart("`r", "`n")
        if ($c -eq '' -or $c -like '--*') { continue }
        $bits = $c -split "`r`n`r`n", 2
        if ($bits.Count -lt 2) { continue }
        $ph = $bits[0]; $body = $bits[1] -replace '\s', ''
        if ($body -eq '') { continue }
        $pe = 'base64'
        if ($ph -match 'Content-Transfer-Encoding:\s*([^\r\n;]+)') { $pe = $Matches[1].Trim() }
        if ($ph -match 'text/html') {
            try { $out.Html = Decode-Body $body $pe } catch { }
        } elseif ($ph -match 'text/plain') {
            try { $out.Text = Decode-Body $body $pe } catch { }
        } elseif ($ph -match 'image/png') {
            $cid = ''; if ($ph -match 'Content-ID:\s*<([^>]+)>') { $cid = $Matches[1] }
            $name = 'calendar.png'
            if ($ph -match 'filename="([^"]+)"') { $name = $Matches[1] }
            elseif ($ph -match 'name="([^"]+)"') { $name = $Matches[1] }
            try { $out.Images += [pscustomobject]@{ Cid = $cid; Name = $name
                                                    Bytes = [Convert]::FromBase64String($body) } } catch { }
        }
    }
    if (-not $out.To) { throw "no To: address in the file" }
    if (-not $out.Html -and -not $out.Text) { throw "no message body could be read" }
    return $out
}

function Pick-Folder {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = 'Where are the .eml drafts?'
        if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $d.SelectedPath }
    } catch { }
    return $null
}

# Everything this prints also goes into outlook-load-log.txt beside the script, so if the
# window dies before you can read it there is still a record. Clear-Host used to run here
# and wiped the launcher's own output with it, which is the opposite of helpful.
$logPath = $null
try {
    $base = $PSScriptRoot
    if (-not $base) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
    if ($base) {
        $logPath = Join-Path $base 'outlook-load-log.txt'
        Start-Transcript -LiteralPath $logPath -Append -ErrorAction Stop | Out-Null
    }
} catch { $logPath = $null }

Say 'Load the drafts into Outlook' 'Cyan'
Line

# ------------------------------------------------------------------ find the drafts
$dir = $PSScriptRoot
if (-not $dir) { $dir = Split-Path -Parent $MyInvocation.MyCommand.Path }
$files = @(Get-ChildItem -LiteralPath $dir -Filter *.eml -File -ErrorAction SilentlyContinue)

if ($files.Count -eq 0) {
    Say "No .eml files sitting next to this script." 'Yellow'
    Say "Pick the folder the tracker wrote them into." 'Yellow'
    $dir = Pick-Folder
    if (-not $dir) { Say 'Nothing picked. Stopping.' 'Yellow'; Read-Host 'Press Enter to close'; exit }
    $files = @(Get-ChildItem -LiteralPath $dir -Filter *.eml -File -ErrorAction SilentlyContinue)
}
if ($files.Count -eq 0) {
    Say "There are no .eml files in:" 'Red'
    Say "  $dir"
    Say "Run Email Every Trade Partner in the tracker first." 'Yellow'
    Read-Host 'Press Enter to close'; exit
}

Say "$($files.Count) draft$(if ($files.Count -ne 1) {'s'}) in:"
Say "  $dir" 'White'
Line

# ------------------------------------------------------------------ drafts, or send
Say 'What should happen to them?'
Say '  D   put them in your Outlook Drafts - nothing is sent        (default)' 'Green'
Say '  S   send them, now, for real' 'Yellow'
Say '  Q   quit'
$mode = (Read-Host 'D, S or Q').Trim().ToUpper()
if ($mode -eq 'Q') { exit }
if ($mode -ne 'S') { $mode = 'D' }

if ($mode -eq 'S') {
    Line
    Say "This will SEND $($files.Count) email$(if ($files.Count -ne 1) {'s'}) to trade partners." 'Red'
    Say 'There is no undo. Type the word SEND to go ahead, anything else to stop.' 'Red'
    if ((Read-Host 'Type SEND') -ne 'SEND') {
        Say 'Stopped. Nothing was sent.' 'Yellow'; Read-Host 'Press Enter to close'; exit
    }
}

# ------------------------------------------------------------------ Outlook
Line
Say 'Opening Outlook...'
try {
    $ol = New-Object -ComObject Outlook.Application
    $ns = $ol.GetNamespace('MAPI')
    $drafts = $ns.GetDefaultFolder(16)          # 16 = Drafts
} catch {
    Say 'Could not talk to Outlook.' 'Red'
    Say "  $($_.Exception.Message)" 'Red'
    Say 'Outlook has to be installed on this computer (the desktop one, not the web page).' 'Yellow'
    Read-Host 'Press Enter to close'; exit
}
Say "Talking to Outlook. Drafts folder: $($drafts.FolderPath)" 'Green'
$startCount = 0
try { $startCount = $drafts.Items.Count } catch { }
try { Say "  Outlook version $($ol.Version). Drafts holds $startCount item(s) right now." 'DarkGray' } catch { }

# Nothing can hand a draft to the NEW Outlook directly - it has no way in for a script.
# What makes a draft appear there is classic Outlook pushing it up to the server mailbox,
# which both programs read. So the thing that matters is whether classic is actually
# connected. Saved while it is offline, a draft sits in the local file and nobody else
# ever sees it.
function ConnWords($v) {
    switch ($v) {
        0   { 'not an Exchange mailbox' }
        100 { 'OFFLINE' }
        200 { 'cached, but OFFLINE' }
        300 { 'DISCONNECTED' }
        400 { 'cached, but DISCONNECTED' }
        500 { 'cached, connected (headers only)' }
        600 { 'cached, connected (still downloading)' }
        700 { 'cached and connected' }
        800 { 'online' }
        default { "unknown ($v)" }
    }
}
$connMode = $null
try { $connMode = $ns.ExchangeConnectionMode } catch { }
$offline = $false
try { $offline = [bool]$ns.Offline } catch { }
if ($connMode -ne $null) {
    $words = ConnWords $connMode
    if ($connMode -in 100, 200, 300, 400) {
        Say "  Connection: $words" 'Red'
        Say '  While classic Outlook is in that state, a draft is written to this computer' 'Red'
        Say '  only. It will not reach the new Outlook, your phone, or anybody else until' 'Red'
        Say '  classic goes back online. In classic Outlook: Send / Receive tab, and turn' 'Red'
        Say '  OFF "Work Offline".' 'Red'
    } else {
        Say "  Connection: $words" 'DarkGray'
    }
}
if ($offline) { Say '  Outlook reports itself as OFFLINE.' 'Red' }

$PR_CID    = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'   # Content-ID
$PR_HIDDEN = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'   # hide from the clip list

# Outlook will save a draft with any old text in the To box, but it will not SEND until
# every recipient has been resolved to something it recognises. Two things stop that:
#
#   * an email file separates addresses with COMMAS, which is correct for mail, while
#     Outlook's To box wants SEMICOLONS - give it "a@x.com, b@y.com" and it reads the lot
#     as one name it has never heard of
#   * nothing resolves them unless you ask
#
# "Outlook does not recognize one or more names" is that error, and it is why putting
# them in Drafts worked while sending did not.
function Set-Recipients($m, $to) {
    $list = @(($to -split '[;,]') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $list.Count) { throw "there is no address to send to" }
    foreach ($a in $list) {
        $r = $m.Recipients.Add($a)
        $r.Type = 1                                   # 1 = To
    }
    $null = $m.Recipients.ResolveAll()
    $bad = @()
    for ($i = 1; $i -le $m.Recipients.Count; $i++) {
        $r = $m.Recipients.Item($i)
        if (-not $r.Resolved) { $bad += $r.Name }
    }
    if ($bad.Count) { throw "Outlook would not accept $($bad -join ', ') as an address" }
    return ($list -join '; ')
}

# ---- the main route: read the file, let Outlook build the message from its parts ----
function Load-ByRebuilding($file) {
    $p = Parse-Eml $file.FullName
    $m = $ol.CreateItem(0)                      # 0 = a mail item, which saves to Drafts
    $toShown = Set-Recipients $m $p.To
    $m.Subject = $p.Subject

    # The picture has to be attached and given its Content-ID BEFORE the HTML goes in,
    # or Outlook has nothing for the <img cid:...> to point at and drops it.
    $tmps = @()
    foreach ($img in $p.Images) {
        $tmp = Join-Path $env:TEMP ("bh_" + [Guid]::NewGuid().ToString('N').Substring(0, 8) + "_" + $img.Name)
        [IO.File]::WriteAllBytes($tmp, $img.Bytes)
        $tmps += $tmp
        $att = $m.Attachments.Add($tmp, 1, 0, $img.Name)
        if ($img.Cid) {
            try { $att.PropertyAccessor.SetProperty($PR_CID, $img.Cid) } catch { }
            try { $att.PropertyAccessor.SetProperty($PR_HIDDEN, $true) } catch { }
        }
    }
    if ($p.Html) { $m.HTMLBody = $p.Html } else { $m.Body = $p.Text }

    $subj = $m.Subject
    if ($mode -eq 'S') {
        $m.Send(); $result = "sent to $toShown"
    } else {
        $n0 = $drafts.Items.Count
        $m.Save()
        # Save() not throwing is not the same as a draft existing. Ask where the item
        # says it lives, and check the folder actually grew. The last version simply
        # announced success, which is how 29 of them went nowhere quietly.
        $where = ''
        try { $where = $m.Parent.FolderPath } catch { }
        $n1 = $n0
        try { $n1 = $drafts.Items.Count } catch { }
        if ($where) { $result = "saved into $where (Drafts went $n0 -> $n1)" }
        elseif ($n1 -gt $n0) { $result = "in Drafts as '$subj' (Drafts went $n0 -> $n1)" }
        else { throw "Outlook accepted it but the Drafts folder did not grow ($n0 -> $n1) and the item reports no folder - it did not actually land anywhere" }
    }

    foreach ($t in $tmps) { try { Remove-Item -LiteralPath $t -Force -ErrorAction SilentlyContinue } catch { } }
    return $result
}

# ---- the fallback: let Windows open it in Outlook and catch the window ----
function Load-ByOpening($file) {
    $before = $ol.Inspectors.Count
    Start-Process -FilePath $file.FullName | Out-Null
    $insp = $null
    for ($i = 0; $i -lt 150 -and -not $insp; $i++) {
        Start-Sleep -Milliseconds 100
        if ($ol.Inspectors.Count -gt $before) { $insp = $ol.Inspectors.Item($ol.Inspectors.Count) }
    }
    if (-not $insp) { throw "Outlook did not open a window for it within 15 seconds" }
    $item = $insp.CurrentItem
    $subj = $item.Subject
    if ($mode -eq 'S') {
        $to = $item.To
        try { $null = $item.Recipients.ResolveAll() } catch { }   # same rule applies here
        $item.Send(); $r = "sent to $to"
        try { $insp.Close(1) } catch { }
        return $r
    }
    # An item opened from a file can "save" straight back to the file it came from, which
    # looks like success and leaves Drafts empty. So this watches the folder, not the call.
    $n0 = $drafts.Items.Count
    $item.Save()
    $where = ''
    try { $where = $item.Parent.FolderPath } catch { }
    $n1 = $n0
    try { $n1 = $drafts.Items.Count } catch { }
    try { $insp.Close(1) } catch { }            # 1 = discard, the save already happened
    if ($n1 -gt $n0) { return "in Drafts as '$subj' (Drafts went $n0 -> $n1)" }
    if ($where) { return "saved into $where (Drafts did not change: $n0)" }
    throw "the window opened and saved, but nothing appeared in Drafts ($n0 -> $n1) - it saved back to the .eml file instead"
}

$route = 'rebuild'
function Do-One($file) {
    if ($route -eq 'rebuild') { return Load-ByRebuilding $file }
    return Load-ByOpening $file
}

# ------------------------------------------------------------------ the first one alone
Line
Say "Doing the first one only: $($files[0].Name)"
$what = $null
try {
    $what = Load-ByRebuilding $files[0]
    Say "  OK - $what" 'Green'
} catch {
    Say "  The first way did not work: $($_.Exception.Message)" 'Yellow'
    Say "  Trying the other way - a window may flash open and shut." 'Yellow'
    try {
        $what = Load-ByOpening $files[0]
        $route = 'open'
        Say "  OK - $what" 'Green'
    } catch {
        Say "  FAILED - $($_.Exception.Message)" 'Red'
        Line
        Say 'Nothing else was touched and nothing was deleted.' 'Yellow'
        Say 'Send both of those lines to Claude and it can be fixed.' 'Yellow'
        Read-Host 'Press Enter to close'; exit
    }
}
Say "  (route: $route)" 'DarkGray'

Line
Say 'Look in Outlook now. Is that one where you expected it, and does it read right?'
Say 'It can take a minute to turn up - the count above is the proof it was saved. If you' 'DarkGray'
Say 'do not see it yet, search for the subject rather than waiting on the folder list.' 'DarkGray'
$go = (Read-Host "Enter to do the other $($files.Count - 1), or Q to stop here").Trim().ToUpper()
if ($go -eq 'Q') { Say 'Stopped. Only the first one was done.' 'Yellow'; Read-Host 'Press Enter to close'; exit }

# ------------------------------------------------------------------ the rest
Line
$done = 1
$failed = @()
for ($i = 1; $i -lt $files.Count; $i++) {
    $f = $files[$i]
    Write-Host ("  {0,3}/{1}  {2}" -f ($i + 1), $files.Count, $f.Name) -NoNewline
    try {
        $r = Do-One $f
        Write-Host "   $r" -ForegroundColor DarkGreen
        $done++
    } catch {
        Write-Host "   FAILED" -ForegroundColor Red
        $failed += "$($f.Name) :: $($_.Exception.Message)"
    }
}

Line
if ($mode -eq 'S') { Say "$done sent." 'Green' }
else {
    $endCount = $startCount
    try { $endCount = $drafts.Items.Count } catch { }
    Say "$done handed over. Drafts went from $startCount to $endCount." 'Green'
    if ($endCount -le $startCount) {
        Say 'That is the problem: the count did not move, so they are not in Drafts.' 'Red'
        Say 'Send this whole window to Claude.' 'Yellow'
    } else {
        # Saved is not the same as uploaded. Until classic Outlook pushes them to the
        # server mailbox, the new Outlook (and your phone, and anyone else) sees nothing,
        # because they all read the server rather than this computer's copy. Asking for a
        # send/receive makes that happen now instead of whenever Outlook felt like it.
        Say ''
        Say 'Pushing them up to the server, so the new Outlook can see them...' 'Cyan'
        $pushed = $false
        try { $ns.SendAndReceive($false); $pushed = $true } catch {
            Say "  Could not start a send/receive: $($_.Exception.Message)" 'Yellow'
        }
        if ($pushed) {
            Start-Sleep -Seconds 4
            $after = $endCount
            try { $after = $drafts.Items.Count } catch { }
            Say "  Done. Drafts now holds $after." 'Green'
            try {
                $m2 = $ns.ExchangeConnectionMode
                if ($m2 -in 100, 200, 300, 400) {
                    Say "  But Outlook is still $(ConnWords $m2) - they are on this computer only" 'Red'
                    Say '  until it reconnects. Turn off Work Offline in classic Outlook.' 'Red'
                }
            } catch { }
        }
        Say ''
        Say 'Open Drafts, check them, press Send. Give the new Outlook a minute to catch up.' 'Green'
    }
}
if ($failed.Count) {
    Say "$($failed.Count) did not go through:" 'Red'
    $failed | ForEach-Object { Say "  $_" 'Red' }
    Say 'Their .eml files are untouched - you can still open those by hand.' 'Yellow'
}
Say 'None of the .eml files were deleted.' 'DarkGray'
Line
Read-Host 'Press Enter to close'
