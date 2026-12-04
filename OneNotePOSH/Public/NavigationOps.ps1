# Public/NavigationOps.ps1 - UI navigation and OneNote desktop/web hyperlinks

function Show-OneNoteObject {
    <#
    .SYNOPSIS
        Navigate the OneNote Desktop window to a specific notebook, section, or page.
    .PARAMETER ObjectId
        Hierarchy object ID (notebook, section, or page).
    .PARAMETER PageObjectId
        Optional content element objectID within the page.
    .PARAMETER NewWindow
        Open in a new OneNote window.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Show-OneNoteObject -ObjectId $page.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$ObjectId,
        [string]$PageObjectId = '',
        [switch]$NewWindow,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId -ParamName 'ObjectId' -CallerName 'Show-OneNoteObject'
    $app = Connect-OneNoteSession
    $app.NavigateTo($ObjectId, $PageObjectId, [bool]$NewWindow)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status   = 'navigated'
        objectId = $ObjectId
    }) -AsJson:$AsJson
}

function Get-OneNoteHyperlink {
    <#
    .SYNOPSIS
        Generate a onenote:// desktop hyperlink to a notebook, section, page, or page element.
    .PARAMETER ObjectId
        Hierarchy object ID.
    .PARAMETER PageObjectId
        Optional content element objectID within the page.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteHyperlink -ObjectId $page.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$ObjectId,
        [string]$PageObjectId = '',
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId -ParamName 'ObjectId' -CallerName 'Get-OneNoteHyperlink'
    $app = Connect-OneNoteSession
    $link = ''
    $app.GetHyperlinkToObject($ObjectId, $PageObjectId, [ref]$link)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        objectId  = $ObjectId
        hyperlink = $link
    }) -AsJson:$AsJson
}

function Get-OneNoteWebHyperlink {
    <#
    .SYNOPSIS
        Generate a web (SharePoint/OneDrive) hyperlink to a cloud-synced OneNote object.
    .PARAMETER ObjectId
        Hierarchy object ID.
    .PARAMETER PageObjectId
        Optional content element objectID within the page.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteWebHyperlink -ObjectId $page.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$ObjectId,
        [string]$PageObjectId = '',
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId -ParamName 'ObjectId' -CallerName 'Get-OneNoteWebHyperlink'
    $app = Connect-OneNoteSession
    $link = ''
    $app.GetWebHyperlinkToObject($ObjectId, $PageObjectId, [ref]$link)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        objectId     = $ObjectId
        webHyperlink = $link
    }) -AsJson:$AsJson
}
