# Public/ApplicationOps.ps1 - Application info, special locations, tips, session close

function Get-OneNoteApplicationInfo {
    <#
    .SYNOPSIS
        Get Microsoft OneNote Desktop session info and notebook count.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteApplicationInfo -AsJson
    #>
    [CmdletBinding()]
    param([switch]$AsJson)

    $app = Connect-OneNoteSession
    $backupDir = ''; $unfiledDir = ''; $defaultDir = ''
    try { $app.GetSpecialLocation(0, [ref]$backupDir) } catch {}
    try { $app.GetSpecialLocation(1, [ref]$unfiledDir) } catch {}
    try { $app.GetSpecialLocation(2, [ref]$defaultDir) } catch {}

    $doc = Get-OneNoteHierarchyDoc -StartNodeId '' -Scope $script:ON_SCOPE.notebooks
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $nbCount = $doc.SelectNodes('//one:Notebook', $ns).Count

    $result = [PSCustomObject][ordered]@{
        status                = 'ok'
        powershellEdition     = $PSVersionTable.PSEdition
        powershellVersion     = $PSVersionTable.PSVersion.ToString()
        notebookCount         = $nbCount
        defaultNotebookFolder = $defaultDir
        backupFolder          = $backupDir
        unfiledNotesSection   = $unfiledDir
    }
    Format-OneNoteOutput -Data $result -AsJson:$AsJson
}

function Get-OneNoteSpecialLocation {
    <#
    .SYNOPSIS
        Get a OneNote special folder/file path (backupFolder, unfiledNotes, defaultNotebook).
    .PARAMETER Location
        Location key: backupFolder, unfiledNotes, or defaultNotebook.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteSpecialLocation -Location defaultNotebook -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$Location = 'defaultNotebook',
        [switch]$AsJson
    )

    $locVal = Resolve-OneNoteEnum -Map $script:ON_SPECIAL_LOCATION -Key $Location -EnumName 'Location'
    $app = Connect-OneNoteSession
    $path = ''
    $app.GetSpecialLocation($locVal, [ref]$path)

    $result = [PSCustomObject][ordered]@{
        location = $Location
        path     = $path
    }
    Format-OneNoteOutput -Data $result -AsJson:$AsJson
}

function Get-OneNoteTip {
    <#
    .SYNOPSIS
        Return OneNotePOSH automation tips and COM/XML best practices.
    .PARAMETER Topic
        Optional topic filter: session, xml, search, export, all.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteTip -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$Topic = 'all',
        [switch]$AsJson
    )

    $tips = [ordered]@{
        session = 'OneNotePOSH uses an embedded [ComImport] IApplication interface so it runs natively in both PS 5.1 and PS 7+. Close-OneNoteSession releases the COM ref without quitting OneNote.'
        xml     = 'OneNote stores pages as XML (2013 schema). Prefer Add-OneNoteParagraph, Add-OneNoteHeading, Add-OneNoteBulletList, Add-OneNoteTodo, Add-OneNoteTable, and Add-OneNoteImage over hand-editing raw XML.'
        search  = 'Find-OneNotePage uses Windows Search indexing; pass -IncludeUnindexed to also scan newly created pages.'
        export  = 'Export-OneNoteToPdf and Export-OneNoteToWord work on a NotebookId, SectionId, or PageId via OneNote Publish().'
    }

    $out = if ($Topic -and $Topic -ne 'all' -and $tips.Contains($Topic.ToLower())) {
        [PSCustomObject][ordered]@{ topic = $Topic.ToLower(); tip = $tips[$Topic.ToLower()] }
    } else {
        [PSCustomObject]$tips
    }
    Format-OneNoteOutput -Data $out -AsJson:$AsJson
}

function Close-OneNoteSession {
    <#
    .SYNOPSIS
        Release the OneNote COM reference without quitting the user's OneNote application.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Close-OneNoteSession
    #>
    [CmdletBinding()]
    param([switch]$AsJson)

    Disconnect-OneNoteSession
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'released' }) -AsJson:$AsJson
}
