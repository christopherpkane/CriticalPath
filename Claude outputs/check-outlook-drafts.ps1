# Where are those drafts, actually?
#
# The loader saves through CLASSIC Outlook. The window you are looking at is the NEW
# Outlook. They are two different programs over (usually) the same mailbox, and when one
# shows items the other does not, guessing from the folder list gets nobody anywhere.
#
# This asks Outlook itself: which mailboxes are set up, how many items each one's Drafts
# folder holds, and the subjects of the newest few. It changes nothing - it only reads.
#
# Everything it prints also lands in outlook-drafts-check.txt beside this file.

$ErrorActionPreference = 'Stop'
function Say($t, $c = 'Gray') { Write-Host $t -ForegroundColor $c }
function Line { Write-Host ('-' * 66) -ForegroundColor DarkGray }

$base = $PSScriptRoot
if (-not $base) { $base = Split-Path -Parent $MyInvocation.MyCommand.Path }
try {
    if ($base) { Start-Transcript -LiteralPath (Join-Path $base 'outlook-drafts-check.txt') -Force -ErrorAction Stop | Out-Null }
} catch { }

Say 'Where are the drafts?' 'Cyan'
Line

try {
    $ol = New-Object -ComObject Outlook.Application
    $ns = $ol.GetNamespace('MAPI')
} catch {
    Say 'Could not talk to classic Outlook.' 'Red'
    Say "  $($_.Exception.Message)" 'Red'
    Read-Host 'Press Enter to close'; exit
}

Say "Classic Outlook version: $($ol.Version)"
try { Say "Signed in as: $($ns.CurrentUser.Name)" } catch { }

# The one that decides whether anything reaches the new Outlook.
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
try {
    $cm = $ns.ExchangeConnectionMode
    if ($cm -in 100, 200, 300, 400) {
        Say "Connection: $(ConnWords $cm)" 'Red'
        Say 'That is almost certainly the answer: drafts saved while classic Outlook is' 'Red'
        Say 'offline stay on this computer and never reach the new Outlook.' 'Red'
    } else {
        Say "Connection: $(ConnWords $cm)" 'Green'
    }
} catch { Say 'Connection: could not be read' 'Yellow' }
try { if ([bool]$ns.Offline) { Say 'Outlook reports itself as OFFLINE.' 'Red' } } catch { }
Line

# Every mailbox and PST set up in this profile, and what each one's Drafts holds.
$n = 0
try { $n = $ns.Stores.Count } catch { }
Say "$n mailbox/store(s) in this Outlook profile:" 'Green'

for ($i = 1; $i -le $n; $i++) {
    try { $st = $ns.Stores.Item($i) } catch { continue }
    Say ''
    Say "  $i. $($st.DisplayName)"
    try { Say "     file: $($st.FilePath)" 'DarkGray' } catch { }
    try {
        $d = $st.GetDefaultFolder(16)                 # 16 = Drafts
        $count = $d.Items.Count
        Say "     Drafts: $($d.FolderPath)" 'DarkGray'
        if ($count -gt 0) { Say "     holds $count item(s)" 'Green' }
        else { Say "     holds 0 items" 'Yellow' }

        $show = [Math]::Min(6, $count)
        for ($k = 0; $k -lt $show; $k++) {
            $it = $d.Items.Item($count - $k)
            $subj = ''; $to = ''; $when = ''
            try { $subj = $it.Subject } catch { }
            try { $to = $it.To } catch { }
            try { $when = $it.CreationTime } catch { }
            Say "       - $subj"
            Say "         to: $to"
            Say "         made: $when" 'DarkGray'
        }
        if ($count -gt $show) { Say "       ...and $($count - $show) more" 'DarkGray' }
    } catch {
        Say "     no Drafts folder here ($($_.Exception.Message))" 'Yellow'
    }
}

Line
Say 'If one of those lists your schedule emails, they exist and the problem is only that' 'Yellow'
Say 'the new Outlook is not showing you that folder. If every one says 0, they were never' 'Yellow'
Say 'saved and the loader is lying - send Claude this window either way.' 'Yellow'
Line
try { Stop-Transcript | Out-Null } catch { }
Read-Host 'Press Enter to close'
