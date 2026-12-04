# Private/Session.ps1 - OneNote COM session management (never quits user's OneNote)

function Test-OneNoteAlive {
    if ($null -eq $script:OneNoteSession.App) { return $false }
    try {
        $loc = ''
        $script:OneNoteSession.App.GetSpecialLocation(2, [ref]$loc)
        return $true
    } catch {
        return $false
    }
}

function Connect-OneNoteSession {
    if (Test-OneNoteAlive) {
        return $script:OneNoteSession.App
    }
    Disconnect-OneNoteSession
    $script:OneNoteSession.App = [OneNotePoshInterop.OneNoteFactory]::Create()
    return $script:OneNoteSession.App
}

function Disconnect-OneNoteSession {
    if ($null -ne $script:OneNoteSession.App) {
        try {
            $script:OneNoteSession.App.Dispose()
        } catch {}
        $script:OneNoteSession.App = $null
    }
}
