# Public/PageOps.ps1 - Page CRUD, content reading, rename, move, raw XML

function Get-OneNotePage {
    <#
    .SYNOPSIS
        List pages in a section, notebook, or across all open notebooks.
    .PARAMETER SectionId
        Optional section ID.
    .PARAMETER SectionName
        Optional section name.
    .PARAMETER NotebookName
        Optional notebook name filter.
    .PARAMETER Name
        Optional page title wildcard filter.
    .PARAMETER MaxItems
        Maximum pages to return (default 100).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNotePage -SectionName "Daily" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$SectionId,
        [string]$SectionName,
        [string]$NotebookName,
        [string]$Name,
        [int]$MaxItems = 100,
        [switch]$AsJson
    )

    $startId = ''
    if (-not [string]::IsNullOrWhiteSpace($SectionId)) {
        $startId = $SectionId
    } elseif (-not [string]::IsNullOrWhiteSpace($SectionName)) {
        $startId = Resolve-OneNoteSectionId -SectionName $SectionName -NotebookName $NotebookName -CallerName 'Get-OneNotePage'
    }

    $doc = Get-OneNoteHierarchyDoc -StartNodeId $startId -Scope $script:ON_SCOPE.pages
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    $xpath = if ([string]::IsNullOrWhiteSpace($startId) -and -not [string]::IsNullOrWhiteSpace($NotebookName)) {
        "//one:Notebook[@name='$($NotebookName.Replace("'","''"))']//one:Page"
    } else {
        '//one:Page'
    }

    foreach ($p in $doc.SelectNodes($xpath, $ns)) {
        if ($p.GetAttribute('isInRecycleBin') -eq 'true') { continue }
        $pName = $p.GetAttribute('name')
        if ($Name -and ($pName -notlike $Name)) { continue }
        $parentSec = $p.SelectSingleNode('ancestor::one:Section[1]', $ns)
        $list.Add([PSCustomObject][ordered]@{
            id               = $p.GetAttribute('ID')
            name             = $pName
            sectionName      = if ($parentSec) { $parentSec.GetAttribute('name') } else { $null }
            pageLevel        = [int]$p.GetAttribute('pageLevel')
            dateTime         = $p.GetAttribute('dateTime')
            lastModifiedTime = $p.GetAttribute('lastModifiedTime')
        })
        if ($MaxItems -gt 0 -and $list.Count -ge $MaxItems) { break }
    }

    Format-OneNoteOutput -Data @($list) -AsJson:$AsJson
}

function Get-OneNotePageContent {
    <#
    .SYNOPSIS
        Read a page's title, plain-text paragraphs, and metadata without raw XML noise.
    .PARAMETER PageId
        Page ID from Get-OneNotePage.
    .PARAMETER PageName
        Page title (used if -PageId is omitted).
    .PARAMETER SectionName
        Optional section name to disambiguate -PageName.
    .PARAMETER MaxChars
        Optional character cap for plain text (default 20000).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNotePageContent -PageId $page.id -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PageId,
        [string]$PageName,
        [string]$SectionName,
        [int]$MaxChars = 20000,
        [switch]$AsJson
    )

    $resolvedId = Resolve-OneNotePageId -PageId $PageId -PageName $PageName -SectionName $SectionName -CallerName 'Get-OneNotePageContent'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($resolvedId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)

    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc

    $titleNode = $doc.SelectSingleNode('//one:Title//one:T', $ns)
    $title = if ($titleNode) { ConvertFrom-OneNoteHtml $titleNode.InnerText } else { $doc.DocumentElement.GetAttribute('name') }

    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($t in $doc.SelectNodes('//one:Outline//one:T', $ns)) {
        $plain = ConvertFrom-OneNoteHtml $t.InnerText
        if ($plain -ne '') { $lines.Add($plain) }
    }

    $fullText = $lines -join "`n"
    $truncated = $false
    if ($MaxChars -gt 0 -and $fullText.Length -gt $MaxChars) {
        $fullText  = $fullText.Substring(0, $MaxChars)
        $truncated = $true
    }

    $meta = [ordered]@{}
    foreach ($m in $doc.SelectNodes('/one:Page/one:Meta', $ns)) {
        $meta[$m.GetAttribute('name')] = $m.GetAttribute('content')
    }

    $result = [PSCustomObject][ordered]@{
        id               = $resolvedId
        title            = $title
        lastModifiedTime = $doc.DocumentElement.GetAttribute('lastModifiedTime')
        paragraphCount   = $lines.Count
        truncated        = $truncated
        text             = $fullText
        paragraphs       = @($lines)
        metadata         = $meta
    }
    Format-OneNoteOutput -Data $result -AsJson:$AsJson
}

function Get-OneNotePageXml {
    <#
    .SYNOPSIS
        Retrieve the full OneNote XML of a page (for advanced inspection or round-trip edits).
    .PARAMETER PageId
        Page ID from Get-OneNotePage.
    .PARAMETER PageInfo
        PageInfo detail level: basic, binaryData, selection, binarySelection, fileType, all (default: basic).
    .PARAMETER AsJson
        Return JSON object containing the XML string.
    .EXAMPLE
        Get-OneNotePageXml -PageId $page.id
    #>
    [CmdletBinding()]
    param(
        [string]$PageId,
        [string]$PageInfo = 'basic',
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Get-OneNotePageXml'
    $piVal = Resolve-OneNoteEnum -Map $script:ON_PAGE_INFO -Key $PageInfo -EnumName 'PageInfo'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $piVal, $script:ON_SCHEMA_CURRENT)

    if ($AsJson) {
        return Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ pageId = $PageId; xml = $xmlStr }) -AsJson
    }
    return $xmlStr
}

function New-OneNotePage {
    <#
    .SYNOPSIS
        Create a new OneNote page in a section with an optional title and initial body text.
    .PARAMETER SectionId
        Target section ID.
    .PARAMETER SectionName
        Target section name (used if -SectionId is omitted).
    .PARAMETER NotebookName
        Optional notebook name to disambiguate -SectionName.
    .PARAMETER Title
        Title for the new page.
    .PARAMETER Body
        Optional initial plain-text body (lines become paragraphs).
    .PARAMETER PageLevel
        Page hierarchy level: 1 (top-level), 2 (subpage), 3 (sub-subpage). Default: 1.
    .PARAMETER Style
        NewPageStyle: default, blankWithTitle, blankNoTitle (default: default).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-OneNotePage -SectionName "Meeting Notes" -Title "2026-12-04 Standup" -Body "Agenda item 1" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$SectionId,
        [string]$SectionName,
        [string]$NotebookName,
        [string]$Title,
        [string]$Body,
        [int]$PageLevel = 1,
        [string]$Style = 'default',
        [switch]$AsJson
    )

    $resolvedSecId = Resolve-OneNoteSectionId -SectionId $SectionId -SectionName $SectionName -NotebookName $NotebookName -CallerName 'New-OneNotePage'
    $styleVal = Resolve-OneNoteEnum -Map $script:ON_NEW_PAGE_STYLE -Key $Style -EnumName 'Style'
    $label = if ($Title) { $Title } else { '(untitled page)' }
    if (-not $PSCmdlet.ShouldProcess("$label in $resolvedSecId", 'Create OneNote page')) { return }

    $app = Connect-OneNoteSession
    $pageId = ''
    $app.CreateNewPage($resolvedSecId, [ref]$pageId, $styleVal)

    if ($Title -or $Body -or $PageLevel -gt 1) {
        $xmlStr = ''
        $app.GetPageContent($pageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
        $doc = New-Object System.Xml.XmlDocument
        $doc.LoadXml($xmlStr)
        $ns  = New-OneNoteNamespaceManager -Doc $doc
        $uri = $doc.DocumentElement.NamespaceURI

        if ($PageLevel -ge 1 -and $PageLevel -le 3) {
            $doc.DocumentElement.SetAttribute('pageLevel', "$PageLevel")
        }
        if ($Title) {
            $titleT = $doc.SelectSingleNode('//one:Title//one:T', $ns)
            if ($null -eq $titleT) {
                $titleEl = $doc.CreateElement('one', 'Title', $uri)
                $oe = $doc.CreateElement('one', 'OE', $uri)
                $titleT = $doc.CreateElement('one', 'T', $uri)
                [void]$oe.AppendChild($titleT)
                [void]$titleEl.AppendChild($oe)
                [void]$doc.DocumentElement.PrependChild($titleEl)
            }
            $titleT.RemoveAll()
            [void]$titleT.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $Title)))
        }
        if ($Body) {
            $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns
            foreach ($line in ($Body -split "\r?\n")) {
                $oe = $doc.CreateElement('one', 'OE', $uri)
                $t  = $doc.CreateElement('one', 'T', $uri)
                [void]$t.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $line)))
                [void]$oe.AppendChild($t)
                [void]$oeChildren.AppendChild($oe)
            }
        }
        $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    }

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status    = 'created'
        id        = $pageId
        sectionId = $resolvedSecId
        title     = $Title
        pageLevel = $PageLevel
    }) -AsJson:$AsJson
}

function Rename-OneNotePage {
    <#
    .SYNOPSIS
        Change the title of an existing OneNote page.
    .PARAMETER PageId
        Page ID to rename.
    .PARAMETER NewTitle
        New title text.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Rename-OneNotePage -PageId $page.id -NewTitle "Updated Title" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$PageId,
        [string]$NewTitle,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId   -ParamName 'PageId'   -CallerName 'Rename-OneNotePage'
    Assert-OneNoteParam -Value $NewTitle -ParamName 'NewTitle' -CallerName 'Rename-OneNotePage'
    if (-not $PSCmdlet.ShouldProcess($PageId, "Rename OneNote page to '$NewTitle'")) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI

    $titleT = $doc.SelectSingleNode('//one:Title//one:T', $ns)
    if ($null -eq $titleT) {
        $titleEl = $doc.CreateElement('one', 'Title', $uri)
        $oe = $doc.CreateElement('one', 'OE', $uri)
        $titleT = $doc.CreateElement('one', 'T', $uri)
        [void]$oe.AppendChild($titleT)
        [void]$titleEl.AppendChild($oe)
        [void]$doc.DocumentElement.PrependChild($titleEl)
    }
    $titleT.RemoveAll()
    [void]$titleT.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $NewTitle)))

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status   = 'renamed'
        pageId   = $PageId
        newTitle = $NewTitle
    }) -AsJson:$AsJson
}

function Remove-OneNotePage {
    <#
    .SYNOPSIS
        Delete a OneNote page (moves to recycle bin unless -Permanent is specified).
    .PARAMETER PageId
        Page ID to delete.
    .PARAMETER Permanent
        Permanently delete instead of moving to the notebook recycle bin.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-OneNotePage -PageId $page.id -Confirm:$true -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [string]$PageId,
        [switch]$Permanent,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Remove-OneNotePage'
    if (-not $PSCmdlet.ShouldProcess($PageId, 'Delete OneNote page')) { return }

    $app = Connect-OneNoteSession
    $app.DeleteHierarchy($PageId, [DateTime]::MinValue, [bool]$Permanent)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status    = 'deleted'
        pageId    = $PageId
        permanent = [bool]$Permanent
    }) -AsJson:$AsJson
}

function Move-OneNotePage {
    <#
    .SYNOPSIS
        Move a page to another section via UpdateHierarchy.
    .PARAMETER PageId
        Page ID to move.
    .PARAMETER DestinationSectionId
        Target section ID.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Move-OneNotePage -PageId $page.id -DestinationSectionId $sec.id -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$PageId,
        [string]$DestinationSectionId,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId               -ParamName 'PageId'               -CallerName 'Move-OneNotePage'
    Assert-OneNoteParam -Value $DestinationSectionId -ParamName 'DestinationSectionId' -CallerName 'Move-OneNotePage'
    if (-not $PSCmdlet.ShouldProcess("$PageId -> $DestinationSectionId", 'Move OneNote page')) { return }

    $doc = Get-OneNoteHierarchyDoc -StartNodeId $DestinationSectionId -Scope $script:ON_SCOPE.pages
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $secNode = $doc.SelectSingleNode('//one:Section', $ns)
    if ($null -eq $secNode) { throw "Move-OneNotePage: Destination section '$DestinationSectionId' not found." }

    $pageRef = $doc.CreateElement('one', 'Page', $doc.DocumentElement.NamespaceURI)
    $pageRef.SetAttribute('ID', $PageId)
    [void]$secNode.AppendChild($pageRef)

    $app = Connect-OneNoteSession
    $app.UpdateHierarchy($doc.OuterXml, $script:ON_SCHEMA_CURRENT)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status               = 'moved'
        pageId               = $PageId
        destinationSectionId = $DestinationSectionId
    }) -AsJson:$AsJson
}

function Set-OneNotePageXml {
    <#
    .SYNOPSIS
        Write raw OneNote XML changes directly to a page via UpdatePageContent.
    .PARAMETER PageXml
        Valid OneNote 2013 schema Page XML string.
    .PARAMETER Force
        Force update even if the page was modified concurrently.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-OneNotePageXml -PageXml $xml -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$PageXml,
        [switch]$Force,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageXml -ParamName 'PageXml' -CallerName 'Set-OneNotePageXml'
    if (-not $PSCmdlet.ShouldProcess('OneNote Page XML', 'Update page content')) { return }

    $app = Connect-OneNoteSession
    $app.UpdatePageContent($PageXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, [bool]$Force)

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status = 'updated'
    }) -AsJson:$AsJson
}
