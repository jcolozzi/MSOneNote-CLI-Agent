# Public/SearchExportOps.ps1 - Full-text search, metadata search/write, and PDF/Word/MHT/XPS export

function Find-OneNotePage {
    <#
    .SYNOPSIS
        Search OneNote pages by text query (uses OneNote's built-in FindPages API).
    .PARAMETER SearchText
        Search query string.
    .PARAMETER StartNodeId
        Optional notebook or section ID to limit search scope (empty = all notebooks).
    .PARAMETER IncludeUnindexed
        Also scan pages not yet indexed by Windows Search.
    .PARAMETER MaxResults
        Maximum matching pages to return (default 50).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-OneNotePage -SearchText "budget" -IncludeUnindexed -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$SearchText,
        [string]$StartNodeId = '',
        [switch]$IncludeUnindexed,
        [int]$MaxResults = 50,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $SearchText -ParamName 'SearchText' -CallerName 'Find-OneNotePage'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.FindPages($StartNodeId, $SearchText, [ref]$xmlStr, [bool]$IncludeUnindexed, $false, $script:ON_SCHEMA_CURRENT)

    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    foreach ($p in $doc.SelectNodes('//one:Page', $ns)) {
        if ($p.GetAttribute('isInRecycleBin') -eq 'true') { continue }
        $sec = $p.SelectSingleNode('ancestor::one:Section[1]', $ns)
        $nb  = $p.SelectSingleNode('ancestor::one:Notebook[1]', $ns)
        $list.Add([PSCustomObject][ordered]@{
            id               = $p.GetAttribute('ID')
            name             = $p.GetAttribute('name')
            sectionName      = if ($sec) { $sec.GetAttribute('name') } else { $null }
            notebookName     = if ($nb)  { $nb.GetAttribute('name') }  else { $null }
            lastModifiedTime = $p.GetAttribute('lastModifiedTime')
        })
        if ($MaxResults -gt 0 -and $list.Count -ge $MaxResults) { break }
    }

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        searchText = $SearchText
        count      = $list.Count
        results    = @($list)
    }) -AsJson:$AsJson
}

function Find-OneNoteMeta {
    <#
    .SYNOPSIS
        Find pages that have a specific OneNote custom metadata key (<one:Meta name='...'>).
    .PARAMETER MetaName
        Metadata key name to search for.
    .PARAMETER StartNodeId
        Optional notebook or section ID to limit scope.
    .PARAMETER IncludeUnindexed
        Include pages not yet indexed by Windows Search.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-OneNoteMeta -MetaName "ProjectCode" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$MetaName,
        [string]$StartNodeId = '',
        [switch]$IncludeUnindexed,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $MetaName -ParamName 'MetaName' -CallerName 'Find-OneNoteMeta'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.FindMeta($StartNodeId, $MetaName, [ref]$xmlStr, [bool]$IncludeUnindexed, $script:ON_SCHEMA_CURRENT)

    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $list = [System.Collections.Generic.List[object]]::new()

    foreach ($p in $doc.SelectNodes('//one:Page', $ns)) {
        $list.Add([PSCustomObject][ordered]@{
            id               = $p.GetAttribute('ID')
            name             = $p.GetAttribute('name')
            lastModifiedTime = $p.GetAttribute('lastModifiedTime')
        })
    }

    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        metaName = $MetaName
        count    = $list.Count
        results  = @($list)
    }) -AsJson:$AsJson
}

function Set-OneNotePageMeta {
    <#
    .SYNOPSIS
        Set or update a custom metadata key/value (<one:Meta>) on a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Name
        Metadata key name.
    .PARAMETER Content
        Metadata value.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-OneNotePageMeta -PageId $page.id -Name "ProjectCode" -Content "PRJ-042" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string]$Name,
        [string]$Content,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Set-OneNotePageMeta'
    Assert-OneNoteParam -Value $Name   -ParamName 'Name'   -CallerName 'Set-OneNotePageMeta'
    if (-not $PSCmdlet.ShouldProcess($PageId, "Set metadata '$Name'")) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI

    $existing = $doc.SelectSingleNode("/one:Page/one:Meta[@name='$($Name.Replace("'","''"))']", $ns)
    if ($null -ne $existing) {
        $existing.SetAttribute('content', $Content)
    } else {
        $metaEl = $doc.CreateElement('one', 'Meta', $uri)
        $metaEl.SetAttribute('name', $Name)
        $metaEl.SetAttribute('content', $Content)
        [void]$doc.DocumentElement.PrependChild($metaEl)
    }

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'set'; pageId = $PageId; name = $Name; content = $Content }) -AsJson:$AsJson
}

function Export-OneNoteToPdf {
    <#
    .SYNOPSIS
        Export a OneNote notebook, section, or page to PDF.
    .PARAMETER ObjectId
        Notebook, section, or page ID.
    .PARAMETER OutputPath
        Destination .pdf file path.
    .PARAMETER Overwrite
        Replace an existing file at -OutputPath.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-OneNoteToPdf -ObjectId $page.id -OutputPath "C:\export\page.pdf" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$ObjectId,
        [string]$OutputPath,
        [switch]$Overwrite,
        [switch]$AsJson
    )

    Export-OneNoteObject -ObjectId $ObjectId -OutputPath $OutputPath -Format 'pdf' -Overwrite:$Overwrite -AsJson:$AsJson
}

function Export-OneNoteToWord {
    <#
    .SYNOPSIS
        Export a OneNote notebook, section, or page to a Word document (.docx/.doc).
    .PARAMETER ObjectId
        Notebook, section, or page ID.
    .PARAMETER OutputPath
        Destination .docx or .doc file path.
    .PARAMETER Overwrite
        Replace an existing file at -OutputPath.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-OneNoteToWord -ObjectId $page.id -OutputPath "C:\export\page.docx" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$ObjectId,
        [string]$OutputPath,
        [switch]$Overwrite,
        [switch]$AsJson
    )

    Export-OneNoteObject -ObjectId $ObjectId -OutputPath $OutputPath -Format 'docx' -Overwrite:$Overwrite -AsJson:$AsJson
}

function Export-OneNoteObject {
    <#
    .SYNOPSIS
        Publish a OneNote notebook, section, or page to pdf, docx, doc, mht, xps, onenote, onepkg, emf, or html.
    .PARAMETER ObjectId
        Notebook, section, or page ID.
    .PARAMETER OutputPath
        Destination file path.
    .PARAMETER Format
        Export format: pdf, docx, doc, mht, xps, onenote, onepkg, emf, html.
    .PARAMETER Overwrite
        Replace an existing file at -OutputPath.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-OneNoteObject -ObjectId $sec.id -OutputPath "C:\export\notes.mht" -Format mht -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [string]$ObjectId,
        [string]$OutputPath,
        [string]$Format = 'pdf',
        [switch]$Overwrite,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $ObjectId   -ParamName 'ObjectId'   -CallerName 'Export-OneNoteObject'
    Assert-OneNoteParam -Value $OutputPath -ParamName 'OutputPath' -CallerName 'Export-OneNoteObject'

    $fmtVal   = Resolve-OneNoteEnum -Map $script:ON_PUBLISH_FORMAT -Key $Format -EnumName 'Format'
    $resolved = [System.IO.Path]::GetFullPath($OutputPath)
    if (Test-Path -LiteralPath $resolved) {
        if (-not $Overwrite) {
            throw "Export-OneNoteObject: File already exists: $resolved. Pass -Overwrite to replace it."
        }
        Remove-Item -LiteralPath $resolved -Force
    }
    $dir = [System.IO.Path]::GetDirectoryName($resolved)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    if (-not $PSCmdlet.ShouldProcess($resolved, "Export OneNote object ($Format)")) { return }

    $app = Connect-OneNoteSession
    $app.Publish($ObjectId, $resolved, $fmtVal, '')

    $size = if (Test-Path -LiteralPath $resolved) { (Get-Item -LiteralPath $resolved).Length } else { 0 }
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{
        status     = 'exported'
        objectId   = $ObjectId
        outputPath = $resolved
        format     = $Format
        sizeBytes  = $size
    }) -AsJson:$AsJson
}
