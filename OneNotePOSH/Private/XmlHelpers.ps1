# Private/XmlHelpers.ps1 - OneNote XML hierarchy & page content helpers

function Get-OneNoteHierarchyDoc {
    param(
        [string]$StartNodeId = '',
        [int]$Scope = 4
    )
    $app = Connect-OneNoteSession
    $xmlStr = ''
    $app.GetHierarchy($StartNodeId, $Scope, [ref]$xmlStr, $script:ON_SCHEMA_CURRENT)
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($xmlStr)
    return $doc
}

function New-OneNoteNamespaceManager {
    param([System.Xml.XmlDocument]$Doc)
    $ns = New-Object System.Xml.XmlNamespaceManager($Doc.NameTable)
    $uri = if ($Doc.DocumentElement -and $Doc.DocumentElement.NamespaceURI) {
        $Doc.DocumentElement.NamespaceURI
    } else {
        $script:ON_XML_NS
    }
    $ns.AddNamespace('one', $uri)
    return , $ns
}

function Resolve-OneNoteSectionId {
    param(
        [string]$SectionId,
        [string]$SectionName,
        [string]$NotebookName,
        [string]$CallerName = 'OneNotePOSH'
    )
    if (-not [string]::IsNullOrWhiteSpace($SectionId)) { return $SectionId }
    if ([string]::IsNullOrWhiteSpace($SectionName)) {
        throw "${CallerName}: Specify -SectionId or -SectionName."
    }
    $doc = Get-OneNoteHierarchyDoc -StartNodeId '' -Scope $script:ON_SCOPE.sections
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    $xpath = if (-not [string]::IsNullOrWhiteSpace($NotebookName)) {
        "//one:Notebook[@name='$($NotebookName.Replace("'","''"))']//one:Section"
    } else {
        "//one:Section"
    }
    $nodes = $doc.SelectNodes($xpath, $ns)
    foreach ($n in $nodes) {
        if ($n.GetAttribute('name') -ieq $SectionName) {
            return $n.GetAttribute('ID')
        }
    }
    throw "${CallerName}: Section '$SectionName' not found."
}

function Resolve-OneNotePageId {
    param(
        [string]$PageId,
        [string]$PageName,
        [string]$SectionName,
        [string]$NotebookName,
        [string]$CallerName = 'OneNotePOSH'
    )
    if (-not [string]::IsNullOrWhiteSpace($PageId)) { return $PageId }
    if ([string]::IsNullOrWhiteSpace($PageName)) {
        throw "${CallerName}: Specify -PageId or -PageName."
    }
    $startId = ''
    if (-not [string]::IsNullOrWhiteSpace($SectionName)) {
        $startId = Resolve-OneNoteSectionId -SectionName $SectionName -NotebookName $NotebookName -CallerName $CallerName
    }
    $doc = Get-OneNoteHierarchyDoc -StartNodeId $startId -Scope $script:ON_SCOPE.pages
    $ns  = New-OneNoteNamespaceManager -Doc $doc
    foreach ($p in $doc.SelectNodes('//one:Page', $ns)) {
        if ($p.GetAttribute('name') -ieq $PageName) {
            return $p.GetAttribute('ID')
        }
    }
    throw "${CallerName}: Page '$PageName' not found."
}

function Get-OneNoteOrCreateOutline {
    param(
        [System.Xml.XmlDocument]$Doc,
        [System.Xml.XmlNamespaceManager]$Ns
    )
    $uri = $Doc.DocumentElement.NamespaceURI
    $outline = $Doc.SelectSingleNode('//one:Outline[last()]', $Ns)
    if ($null -eq $outline) {
        $outline = $Doc.CreateElement('one', 'Outline', $uri)
        $oeChildren = $Doc.CreateElement('one', 'OEChildren', $uri)
        [void]$outline.AppendChild($oeChildren)
        [void]$Doc.DocumentElement.AppendChild($outline)
    } else {
        $oeChildren = $outline.SelectSingleNode('one:OEChildren', $Ns)
        if ($null -eq $oeChildren) {
            $oeChildren = $Doc.CreateElement('one', 'OEChildren', $uri)
            [void]$outline.AppendChild($oeChildren)
        }
    }
    return $oeChildren
}
