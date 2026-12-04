# Public/ContentOps.ps1 - High-level content authoring (paragraphs, headings, bullets, to-dos, tables, images)

function Add-OneNoteParagraph {
    <#
    .SYNOPSIS
        Append one or more text paragraphs to a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Text
        Text to append (newline-delimited lines become separate paragraphs).
    .PARAMETER Bold
        Apply bold formatting.
    .PARAMETER Italic
        Apply italic formatting.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteParagraph -PageId $page.id -Text "Summary of findings." -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string]$Text,
        [switch]$Bold,
        [switch]$Italic,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Add-OneNoteParagraph'
    Assert-OneNoteParam -Value $Text   -ParamName 'Text'   -CallerName 'Add-OneNoteParagraph'
    if (-not $PSCmdlet.ShouldProcess($PageId, 'Append paragraph to OneNote page')) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI
    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns

    $count = 0
    foreach ($line in ($Text -split "\r?\n")) {
        $html = ConvertTo-OneNoteEscapedHtml $line
        if ($Bold)   { $html = "<span style='font-weight:bold'>$html</span>" }
        if ($Italic) { $html = "<span style='font-style:italic'>$html</span>" }
        $oe = $doc.CreateElement('one', 'OE', $uri)
        $t  = $doc.CreateElement('one', 'T', $uri)
        [void]$t.AppendChild($doc.CreateCDataSection($html))
        [void]$oe.AppendChild($t)
        [void]$oeChildren.AppendChild($oe)
        $count++
    }

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; paragraphsAdded = $count }) -AsJson:$AsJson
}

function Add-OneNoteHeading {
    <#
    .SYNOPSIS
        Append a styled heading (Level 1-3) to a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Text
        Heading text.
    .PARAMETER Level
        Heading level: 1 (16pt), 2 (14pt), or 3 (12pt). Default: 1.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteHeading -PageId $page.id -Text "Action Items" -Level 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string]$Text,
        [ValidateRange(1, 3)]
        [int]$Level = 1,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Add-OneNoteHeading'
    Assert-OneNoteParam -Value $Text   -ParamName 'Text'   -CallerName 'Add-OneNoteHeading'
    if (-not $PSCmdlet.ShouldProcess($PageId, "Append H$Level heading '$Text'")) { return }

    $style = switch ($Level) {
        1 { "font-size:16.0pt;color:#1E4E79;font-weight:bold" }
        2 { "font-size:14.0pt;color:#2E75B5;font-weight:bold" }
        3 { "font-size:12.0pt;color:#5B9BD5;font-weight:bold" }
    }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI
    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns

    $oe = $doc.CreateElement('one', 'OE', $uri)
    $oe.SetAttribute('style', $style)
    $t  = $doc.CreateElement('one', 'T', $uri)
    [void]$t.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $Text)))
    [void]$oe.AppendChild($t)
    [void]$oeChildren.AppendChild($oe)

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; heading = $Text; level = $Level }) -AsJson:$AsJson
}

function Add-OneNoteBulletList {
    <#
    .SYNOPSIS
        Append a bulleted list of items to a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Items
        Array of item strings.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteBulletList -PageId $page.id -Items @("First item","Second item") -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string[]]$Items,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Add-OneNoteBulletList'
    if (-not $Items -or $Items.Count -eq 0) { throw 'Add-OneNoteBulletList: -Items is required.' }
    if (-not $PSCmdlet.ShouldProcess($PageId, "Append $($Items.Count) bullet items")) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI
    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns

    foreach ($item in $Items) {
        $oe = $doc.CreateElement('one', 'OE', $uri)
        $listEl = $doc.CreateElement('one', 'List', $uri)
        $bullet = $doc.CreateElement('one', 'Bullet', $uri)
        $bullet.SetAttribute('bullet', '2')
        $bullet.SetAttribute('fontSize', '11.0')
        [void]$listEl.AppendChild($bullet)
        [void]$oe.AppendChild($listEl)
        $t = $doc.CreateElement('one', 'T', $uri)
        [void]$t.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $item)))
        [void]$oe.AppendChild($t)
        [void]$oeChildren.AppendChild($oe)
    }

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; itemCount = $Items.Count }) -AsJson:$AsJson
}

function Add-OneNoteTodo {
    <#
    .SYNOPSIS
        Append one or more To-Do checkbox items to a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Items
        Array of to-do task strings.
    .PARAMETER Completed
        Mark added items as completed (default: $false).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteTodo -PageId $page.id -Items @("Review PR","Update docs") -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string[]]$Items,
        [switch]$Completed,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Add-OneNoteTodo'
    if (-not $Items -or $Items.Count -eq 0) { throw 'Add-OneNoteTodo: -Items is required.' }
    if (-not $PSCmdlet.ShouldProcess($PageId, "Append $($Items.Count) To-Do items")) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI

    # Ensure To Do TagDef (index 0, symbol 3) exists
    $tagDef = $doc.SelectSingleNode("/one:Page/one:TagDef[@name='To Do']", $ns)
    $tagIdx = '0'
    if ($null -eq $tagDef) {
        $existingDefs = $doc.SelectNodes('/one:Page/one:TagDef', $ns)
        $tagIdx = "$($existingDefs.Count)"
        $tagDef = $doc.CreateElement('one', 'TagDef', $uri)
        $tagDef.SetAttribute('index', $tagIdx)
        $tagDef.SetAttribute('type', '0')
        $tagDef.SetAttribute('symbol', '3')
        $tagDef.SetAttribute('fontColor', 'automatic')
        $tagDef.SetAttribute('highlightColor', 'none')
        $tagDef.SetAttribute('name', 'To Do')
        [void]$doc.DocumentElement.PrependChild($tagDef)
    } else {
        $tagIdx = $tagDef.GetAttribute('index')
    }

    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns
    $compStr = if ($Completed) { 'true' } else { 'false' }

    foreach ($item in $Items) {
        $oe = $doc.CreateElement('one', 'OE', $uri)
        $tag = $doc.CreateElement('one', 'Tag', $uri)
        $tag.SetAttribute('index', $tagIdx)
        $tag.SetAttribute('completed', $compStr)
        $tag.SetAttribute('disabled', 'false')
        [void]$oe.AppendChild($tag)
        $t = $doc.CreateElement('one', 'T', $uri)
        [void]$t.AppendChild($doc.CreateCDataSection((ConvertTo-OneNoteEscapedHtml $item)))
        [void]$oe.AppendChild($t)
        [void]$oeChildren.AppendChild($oe)
    }

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; todoCount = $Items.Count }) -AsJson:$AsJson
}

function Get-OneNoteTodo {
    <#
    .SYNOPSIS
        List all tagged/To-Do items on a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER IncompleteOnly
        Return only uncompleted items.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-OneNoteTodo -PageId $page.id -IncompleteOnly -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$PageId,
        [switch]$IncompleteOnly,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Get-OneNoteTodo'
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc

    $tagNames = @{}
    foreach ($td in $doc.SelectNodes('/one:Page/one:TagDef', $ns)) {
        $tagNames[$td.GetAttribute('index')] = $td.GetAttribute('name')
    }

    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($oe in $doc.SelectNodes('//one:OE[one:Tag]', $ns)) {
        $tag = $oe.SelectSingleNode('one:Tag', $ns)
        $done = ($tag.GetAttribute('completed') -eq 'true')
        if ($IncompleteOnly -and $done) { continue }
        $idx = $tag.GetAttribute('index')
        $tNode = $oe.SelectSingleNode('one:T', $ns)
        $list.Add([PSCustomObject][ordered]@{
            objectId  = $oe.GetAttribute('objectID')
            tagName   = if ($tagNames.ContainsKey($idx)) { $tagNames[$idx] } else { "Tag#$idx" }
            completed = $done
            text      = if ($tNode) { ConvertFrom-OneNoteHtml $tNode.InnerText } else { '' }
        })
    }

    Format-OneNoteOutput -Data @($list) -AsJson:$AsJson
}

function Add-OneNoteTable {
    <#
    .SYNOPSIS
        Append a table to a OneNote page from headers and 2D row data.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER Headers
        Array of column header strings.
    .PARAMETER Rows
        Array of row arrays (each row matches the column count).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteTable -PageId $page.id -Headers @("Task","Owner") -Rows @(@("Build","Alice"),@("Test","Bob")) -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string[]]$Headers,
        [object[]]$Rows,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId -ParamName 'PageId' -CallerName 'Add-OneNoteTable'
    if (-not $Headers -or $Headers.Count -eq 0) { throw 'Add-OneNoteTable: -Headers is required.' }
    if (-not $PSCmdlet.ShouldProcess($PageId, "Append table ($($Headers.Count) columns)")) { return }

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI
    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns

    $oe = $doc.CreateElement('one', 'OE', $uri)
    $tbl = $doc.CreateElement('one', 'Table', $uri)
    $tbl.SetAttribute('bordersVisible', 'true')
    $tbl.SetAttribute('hasHeaderRow', 'true')

    $colsEl = $doc.CreateElement('one', 'Columns', $uri)
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        $col = $doc.CreateElement('one', 'Column', $uri)
        $col.SetAttribute('index', "$i")
        $col.SetAttribute('width', '140')
        [void]$colsEl.AppendChild($col)
    }
    [void]$tbl.AppendChild($colsEl)

    $addRow = {
        param([object[]]$Cells, [bool]$IsHeader)
        $rowEl = $doc.CreateElement('one', 'Row', $uri)
        for ($c = 0; $c -lt $Headers.Count; $c++) {
            $cellVal = if ($c -lt $Cells.Count -and $null -ne $Cells[$c]) { [string]$Cells[$c] } else { '' }
            $cellEl = $doc.CreateElement('one', 'Cell', $uri)
            $cellOec = $doc.CreateElement('one', 'OEChildren', $uri)
            $cellOe  = $doc.CreateElement('one', 'OE', $uri)
            $cellT   = $doc.CreateElement('one', 'T', $uri)
            $html = ConvertTo-OneNoteEscapedHtml $cellVal
            if ($IsHeader) { $html = "<span style='font-weight:bold'>$html</span>" }
            [void]$cellT.AppendChild($doc.CreateCDataSection($html))
            [void]$cellOe.AppendChild($cellT)
            [void]$cellOec.AppendChild($cellOe)
            [void]$cellEl.AppendChild($cellOec)
            [void]$rowEl.AppendChild($cellEl)
        }
        [void]$tbl.AppendChild($rowEl)
    }

    & $addRow $Headers $true
    $rowCount = 0
    if ($Rows) {
        foreach ($r in $Rows) {
            & $addRow @($r) $false
            $rowCount++
        }
    }

    [void]$oe.AppendChild($tbl)
    [void]$oeChildren.AppendChild($oe)

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; columns = $Headers.Count; dataRows = $rowCount }) -AsJson:$AsJson
}

function Add-OneNoteImage {
    <#
    .SYNOPSIS
        Embed a local image file (PNG/JPG/GIF/BMP) onto a OneNote page.
    .PARAMETER PageId
        Target page ID.
    .PARAMETER ImagePath
        Path to the local image file.
    .PARAMETER AltText
        Optional alternative text for accessibility.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-OneNoteImage -PageId $page.id -ImagePath "C:\diagram.png" -AltText "Architecture diagram" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param(
        [string]$PageId,
        [string]$ImagePath,
        [string]$AltText,
        [switch]$AsJson
    )

    Assert-OneNoteParam -Value $PageId    -ParamName 'PageId'    -CallerName 'Add-OneNoteImage'
    Assert-OneNoteParam -Value $ImagePath -ParamName 'ImagePath' -CallerName 'Add-OneNoteImage'
    $resolved = [System.IO.Path]::GetFullPath($ImagePath)
    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        throw "Add-OneNoteImage: Image file not found: $resolved"
    }
    if (-not $PSCmdlet.ShouldProcess($PageId, "Embed image '$resolved'")) { return }

    $ext = [System.IO.Path]::GetExtension($resolved).TrimStart('.').ToLower()
    if ($ext -eq 'jpeg') { $ext = 'jpg' }
    if ($ext -notin @('png', 'jpg', 'gif', 'bmp', 'emf')) { $ext = 'png' }
    $b64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($resolved))

    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetPageContent($PageId, [ref]$xmlStr, $script:ON_PAGE_INFO.basic, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $uri = $doc.DocumentElement.NamespaceURI
    $oeChildren = Get-OneNoteOrCreateOutline -Doc $doc -Ns $ns

    $oe  = $doc.CreateElement('one', 'OE', $uri)
    $img = $doc.CreateElement('one', 'Image', $uri)
    $img.SetAttribute('format', $ext)
    if ($AltText) { $img.SetAttribute('alt', $AltText) }
    $dataEl = $doc.CreateElement('one', 'Data', $uri)
    $dataEl.InnerText = $b64
    [void]$img.AppendChild($dataEl)
    [void]$oe.AppendChild($img)
    [void]$oeChildren.AppendChild($oe)

    $app.UpdatePageContent($doc.OuterXml, [DateTime]::MinValue, $script:ON_SCHEMA_CURRENT, $true)
    Format-OneNoteOutput -Data ([PSCustomObject][ordered]@{ status = 'added'; pageId = $PageId; image = $resolved; format = $ext }) -AsJson:$AsJson
}
