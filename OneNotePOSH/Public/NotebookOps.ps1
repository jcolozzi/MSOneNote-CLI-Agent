# Public/NotebookOps.ps1 - Notebook and SectionGroup management

function Get-OneNoteNotebook {
    <#
    .SYNOPSIS
        List open OneNote notebooks, optionally filtered by name (supports wildcards).
    .PARAMETER Name
        Optional notebook name or wildcard filter (e.g. "Work*").
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteNotebook -AsJson
    .EXAMPLE
        Get-OneNoteNotebook -Name "Work*" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$Name,
        [switch]$AsJson
    )

    $doc = Get-OneNoteHierarchyDoc -StartNodeId '' -Scope $script:ON_SCOPE.notebooks
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
        $nbName = $nb.GetAttribute('name')
        if ($Name -and ($nbName -notlike $Name)) { continue }
        $list.Add([PSCustomObject][ordered]@{
            id               = $nb.GetAttribute('ID')
            name             = $nbName
            nickname         = $nb.GetAttribute('nickname')
            path             = $nb.GetAttribute('path')
            color            = $nb.GetAttribute('color')
            lastModifiedTime = $nb.GetAttribute('lastModifiedTime')
            isUnread         = ($nb.GetAttribute('isUnread') -eq 'true')
        })
    }

    Format-OneNoteOutput -Data @($list) -AsJson:$AsJson
}

function Open-OneNoteNotebook {
    <#
    .SYNOPSIS
        Open an existing OneNote notebook folder or URL in OneNote Desktop.
    .PARAMETER Path
        Local folder path, UNC path, or SharePoint/OneDrive URL of the notebook.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Open-OneNoteNotebook -Path "C:\Notebooks\ProjectA" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$Path,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $Path -ParamName 'Path' -CallerName 'Open-OneNoteNotebook'
    $app = Connect-OneNoteSession
    $id = ''
    $app.OpenHierarchy($Path, '', [ref]$id, $script:ON_CREATE_TYPE.none)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status = 'opened'
        id     = $id
        path   = $Path
    }) -AsJson:$AsJson
}

function New-OneNoteNotebook {
    <#
    .SYNOPSIS
        Create and open a new local OneNote notebook at the specified folder path.
    .PARAMETER Path
        Folder path for the new notebook.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-OneNoteNotebook -Path "C:\Notebooks\NewProject" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$Path,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $Path -ParamName 'Path' -CallerName 'New-OneNoteNotebook'
    $resolved = [System.IO.Path]::GetFullPath($Path)
    if (-not $PSCmdlet.ShouldProcess($resolved, 'Create OneNote notebook')) { return }

    $app = Connect-OneNoteSession
    $id = ''
    $app.OpenHierarchy($resolved, '', [ref]$id, $script:ON_CREATE_TYPE.notebook)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status = 'created'
        id     = $id
        path   = $resolved
    }) -AsJson:$AsJson
}

function Close-OneNoteNotebook {
    <#
    .SYNOPSIS
        Close an open OneNote notebook (does not delete files on disk).
    .PARAMETER NotebookId
        Notebook ID from Get-OneNoteNotebook.
    .PARAMETER Force
        Force close even if unsynced changes exist.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Close-OneNoteNotebook -NotebookId $nb.id -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$NotebookId,
        [switch]$Force,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $NotebookId -ParamName 'NotebookId' -CallerName 'Close-OneNoteNotebook'
    if (-not $PSCmdlet.ShouldProcess($NotebookId, 'Close OneNote notebook')) { return }

    $app = Connect-OneNoteSession
    $app.CloseNotebook($NotebookId, [bool]$Force)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status     = 'closed'
        notebookId = $NotebookId
    }) -AsJson:$AsJson
}

function Sync-OneNoteHierarchy {
    <#
    .SYNOPSIS
        Trigger a OneNote sync for a notebook, section group, section, or page.
    .PARAMETER ObjectId
        Hierarchy object ID to sync.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Sync-OneNoteHierarchy -ObjectId $nb.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$ObjectId,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId -ParamName 'ObjectId' -CallerName 'Sync-OneNoteHierarchy'
    $app = Connect-OneNoteSession
    $app.SyncHierarchy($ObjectId)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status   = 'sync_started'
        objectId = $ObjectId
    }) -AsJson:$AsJson
}

function Get-OneNoteSectionGroup {
    <#
    .SYNOPSIS
        List section groups in a notebook (or across all notebooks).
    .PARAMETER NotebookId
        Optional notebook ID to scope the search.
    .PARAMETER Name
        Optional wildcard filter on section group name.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteSectionGroup -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$NotebookId = '',
        [string]$Name,
        [switch]$AsJson
    )

    $doc = Get-OneNoteHierarchyDoc -StartNodeId $NotebookId -Scope $script:ON_SCOPE.sections
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    foreach ($sg in $doc.SelectNodes('//one:SectionGroup', $ns)) {
        if ($sg.GetAttribute('isRecycleBin') -eq 'true') { continue }
        $sgName = $sg.GetAttribute('name')
        if ($Name -and ($sgName -notlike $Name)) { continue }
        $list.Add([PSCustomObject][ordered]@{
            id               = $sg.GetAttribute('ID')
            name             = $sgName
            path             = $sg.GetAttribute('path')
            lastModifiedTime = $sg.GetAttribute('lastModifiedTime')
        })
    }

    Format-OneNoteOutput -Data @($list) -AsJson:$AsJson
}

function New-OneNoteSectionGroup {
    <#
    .SYNOPSIS
        Create a new section group inside a notebook or parent section group.
    .PARAMETER ParentId
        Parent notebook ID or section group ID.
    .PARAMETER Name
        Name of the new section group.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-OneNoteSectionGroup -ParentId $nb.id -Name "Archive" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$ParentId,
        [string]$Name,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ParentId -ParamName 'ParentId' -CallerName 'New-OneNoteSectionGroup'
    Assert-OneNoteParam -Value $Name     -ParamName 'Name'     -CallerName 'New-OneNoteSectionGroup'
    if (-not $PSCmdlet.ShouldProcess("$Name in $ParentId", 'Create OneNote section group')) { return }

    $app = Connect-OneNoteSession
    $id = ''
    $app.OpenHierarchy($Name, $ParentId, [ref]$id, $script:ON_CREATE_TYPE.folder)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status   = 'created'
        id       = $id
        name     = $Name
        parentId = $ParentId
    }) -AsJson:$AsJson
}
