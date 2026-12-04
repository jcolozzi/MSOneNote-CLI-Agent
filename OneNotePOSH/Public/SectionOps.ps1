# Public/SectionOps.ps1 - Section CRUD, merge, hierarchy, and parent lookup

function Get-OneNoteSection {
    <#
    .SYNOPSIS
        List sections across all notebooks or within a specific notebook/section group.
    .PARAMETER NotebookId
        Optional notebook or section group ID.
    .PARAMETER NotebookName
        Optional notebook name filter.
    .PARAMETER Name
        Optional section name or wildcard filter.
    .PARAMETER IncludeRecycleBin
        Include sections inside the notebook recycle bin.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteSection -NotebookName "Work" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$NotebookId = '',
        [string]$NotebookName,
        [string]$Name,
        [switch]$IncludeRecycleBin,
        [switch]$AsJson
    )

    $doc = Get-OneNoteHierarchyDoc -StartNodeId $NotebookId -Scope $script:ON_SCOPE.sections
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    $xpath = if (-not [string]::IsNullOrWhiteSpace($NotebookName)) {
        "//one:Notebook[@name='$($NotebookName.Replace("'","''"))']//one:Section"
    } else {
        '//one:Section'
    }

    foreach ($sec in $doc.SelectNodes($xpath, $ns)) {
        if (-not $IncludeRecycleBin -and $sec.GetAttribute('isInRecycleBin') -eq 'true') { continue }
        $secName = $sec.GetAttribute('name')
        if ($Name -and ($secName -notlike $Name)) { continue }
        $parentNb = $sec.SelectSingleNode('ancestor::one:Notebook[1]', $ns)
        $list.Add([PSCustomObject][ordered]@{
            id               = $sec.GetAttribute('ID')
            name             = $secName
            notebookName     = if ($parentNb) { $parentNb.GetAttribute('name') } else { $null }
            path             = $sec.GetAttribute('path')
            color            = $sec.GetAttribute('color')
            lastModifiedTime = $sec.GetAttribute('lastModifiedTime')
            encrypted        = ($sec.GetAttribute('encrypted') -eq 'true')
        })
    }

    Format-OneNoteOutput -Data @($list) -AsJson:$AsJson
}

function New-OneNoteSection {
    <#
    .SYNOPSIS
        Create a new section (.one) inside a notebook or section group.
    .PARAMETER ParentId
        Parent notebook ID or section group ID.
    .PARAMETER Name
        Section name (".one" extension is appended automatically if omitted).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-OneNoteSection -ParentId $nb.id -Name "Meeting Notes" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$ParentId,
        [string]$Name,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ParentId -ParamName 'ParentId' -CallerName 'New-OneNoteSection'
    Assert-OneNoteParam -Value $Name     -ParamName 'Name'     -CallerName 'New-OneNoteSection'

    $fileName = if ($Name.EndsWith('.one', [System.StringComparison]::OrdinalIgnoreCase)) { $Name } else { "$Name.one" }
    if (-not $PSCmdlet.ShouldProcess("$fileName in $ParentId", 'Create OneNote section')) { return }

    $app = Connect-OneNoteSession
    $id = ''
    $app.OpenHierarchy($fileName, $ParentId, [ref]$id, $script:ON_CREATE_TYPE.section)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status   = 'created'
        id       = $id
        name     = $Name
        parentId = $ParentId
    }) -AsJson:$AsJson
}

function Rename-OneNoteSection {
    <#
    .SYNOPSIS
        Rename an existing OneNote section.
    .PARAMETER SectionId
        Section ID from Get-OneNoteSection.
    .PARAMETER NewName
        New name for the section.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Rename-OneNoteSection -SectionId $sec.id -NewName "Q4 Notes" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$SectionId,
        [string]$NewName,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $SectionId -ParamName 'SectionId' -CallerName 'Rename-OneNoteSection'
    Assert-OneNoteParam -Value $NewName   -ParamName 'NewName'   -CallerName 'Rename-OneNoteSection'
    if (-not $PSCmdlet.ShouldProcess($SectionId, "Rename OneNote section to '$NewName'")) { return }

    $doc = Get-OneNoteHierarchyDoc -StartNodeId $SectionId -Scope $script:ON_SCOPE.self
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $node = $doc.SelectSingleNode('//one:Section', $ns)
    if ($null -eq $node) { throw "Rename-OneNoteSection: Section '$SectionId' not found." }
    $node.SetAttribute('name', $NewName)

    $app = Connect-OneNoteSession
    $app.UpdateHierarchy($doc.OuterXml, $script:ON_SCHEMA_CURRENT)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status    = 'renamed'
        sectionId = $SectionId
        newName   = $NewName
    }) -AsJson:$AsJson
}

function Remove-OneNoteSection {
    <#
    .SYNOPSIS
        Delete a OneNote section (moves to recycle bin unless -Permanent is specified).
    .PARAMETER SectionId
        Section ID to delete.
    .PARAMETER Permanent
        Permanently delete instead of moving to the notebook recycle bin.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-OneNoteSection -SectionId $sec.id -Confirm:$true -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [string]$SectionId,
        [switch]$Permanent,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $SectionId -ParamName 'SectionId' -CallerName 'Remove-OneNoteSection'
    if (-not $PSCmdlet.ShouldProcess($SectionId, 'Delete OneNote section')) { return }

    $app = Connect-OneNoteSession
    $app.DeleteHierarchy($SectionId, [DateTime]::MinValue, [bool]$Permanent)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status    = 'deleted'
        sectionId = $SectionId
        permanent = [bool]$Permanent
    }) -AsJson:$AsJson
}

function Merge-OneNoteSection {
    <#
    .SYNOPSIS
        Merge all pages from a source section into a destination section.
    .PARAMETER SourceSectionId
        Source section ID.
    .PARAMETER DestinationSectionId
        Destination section ID.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Merge-OneNoteSection -SourceSectionId $s1.id -DestinationSectionId $s2.id -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [string]$SourceSectionId,
        [string]$DestinationSectionId,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $SourceSectionId      -ParamName 'SourceSectionId'      -CallerName 'Merge-OneNoteSection'
    Assert-OneNoteParam -Value $DestinationSectionId -ParamName 'DestinationSectionId' -CallerName 'Merge-OneNoteSection'
    if (-not $PSCmdlet.ShouldProcess("$SourceSectionId -> $DestinationSectionId", 'Merge OneNote sections')) { return }

    $app = Connect-OneNoteSession
    $app.MergeSections($SourceSectionId, $DestinationSectionId)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status               = 'merged'
        sourceSectionId      = $SourceSectionId
        destinationSectionId = $DestinationSectionId
    }) -AsJson:$AsJson
}

function Get-OneNoteHierarchy {
    <#
    .SYNOPSIS
        Return raw OneNote hierarchy XML for a given start node and scope.
    .PARAMETER StartNodeId
        Optional start node ID (empty string for root).
    .PARAMETER Scope
        Scope: self, children, notebooks, sections, pages (default: sections).
    .PARAMETER AsJson
        Return JSON string wrapping the XML.
    .EXAMPLE
        Get-OneNoteHierarchy -Scope notebooks
    #>
    [CmdletBinding()]
    param(
        [string]$StartNodeId = '',
        [string]$Scope = 'sections',
        [switch]$AsJson
    )

    $scopeVal = Resolve-OneNoteEnum -Map $script:ON_SCOPE -Key $Scope -EnumName 'Scope'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetHierarchy($StartNodeId, $scopeVal, [ref]$xmlStr, $script:ON_SCHEMA_CURRENT)

    if ($AsJson) {
        return Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
            scope       = $Scope
            startNodeId = $StartNodeId
            xml         = $xmlStr
        }) -AsJson
    }
    return $xmlStr
}

function Get-OneNoteParent {
    <#
    .SYNOPSIS
        Get the parent hierarchy object ID for a page, section, or section group.
    .PARAMETER ObjectId
        Child object ID.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteParent -ObjectId $page.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$ObjectId,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId -ParamName 'ObjectId' -CallerName 'Get-OneNoteParent'
    $app = Connect-OneNoteSession
    $parentId = ''
    $app.GetHierarchyParent($ObjectId, [ref]$parentId)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        objectId = $ObjectId
        parentId = $parentId
    }) -AsJson:$AsJson
}
