# Private/Utilities.ps1 - Formatting, enum resolution, HTML/text helpers

function Format-OneNoteOutput {
    param(
        $Data,
        [switch]$AsJson
    )
    if ($AsJson) {
        if ($null -eq $Data) { return 'null' }
        return ($Data | ConvertTo-Json -Depth 10 -Compress)
    }
    return $Data
}

function Resolve-OneNoteEnum {
    param(
        [hashtable]$Map,
        [string]$Key,
        [string]$EnumName = 'Enum'
    )
    if ([string]::IsNullOrWhiteSpace($Key)) {
        throw "OneNotePOSH: $EnumName value is required. Valid values: $($Map.Keys -join ', ')"
    }
    $lower = $Key.Trim().ToLower()
    foreach ($k in $Map.Keys) {
        if ($k.ToLower() -eq $lower) { return $Map[$k] }
    }
    throw "OneNotePOSH: Unknown $EnumName '$Key'. Valid values: $(($Map.Keys | Sort-Object) -join ', ')"
}

function ConvertTo-OneNoteEscapedHtml {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($Text)
}

function ConvertFrom-OneNoteHtml {
    param([string]$Html)
    if ([string]::IsNullOrWhiteSpace($Html)) { return '' }
    $noTags = [regex]::Replace($Html, '<[^>]+>', '')
    return [System.Net.WebUtility]::HtmlDecode($noTags).Trim()
}

function Assert-OneNoteParam {
    param(
        [string]$Value,
        [string]$ParamName,
        [string]$CallerName
    )
    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "${CallerName}: -$ParamName is required."
    }
}
