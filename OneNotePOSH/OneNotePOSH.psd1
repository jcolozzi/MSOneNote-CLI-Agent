@{
    RootModule           = 'OneNotePOSH.psm1'
    ModuleVersion        = '1.0.0'
    CompatiblePSEditions = @('Desktop', 'Core')
    GUID                 = '6f3a8d42-9c1e-4b75-8e2a-5d19b0c4f831'
    Author               = 'OneNote-POSH'
    Copyright            = '(c) 2026 OneNote-POSH. All rights reserved.'
    Description          = 'PowerShell Microsoft OneNote Desktop COM Automation — works natively in PowerShell 5.1 and PowerShell 7+'
    PowerShellVersion    = '5.1'

    FunctionsToExport    = @(
        # Application
        'Get-OneNoteApplicationInfo'
        'Get-OneNoteSpecialLocation'
        'Get-OneNoteTip'
        'Close-OneNoteSession'

        # Notebooks & Section Groups
        'Get-OneNoteNotebook'
        'Open-OneNoteNotebook'
        'New-OneNoteNotebook'
        'Close-OneNoteNotebook'
        'Sync-OneNoteHierarchy'
        'Get-OneNoteSectionGroup'
        'New-OneNoteSectionGroup'

        # Sections & Hierarchy
        'Get-OneNoteSection'
        'New-OneNoteSection'
        'Rename-OneNoteSection'
        'Remove-OneNoteSection'
        'Merge-OneNoteSection'
        'Get-OneNoteHierarchy'
        'Get-OneNoteParent'

        # Pages
        'Get-OneNotePage'
        'Get-OneNotePageContent'
        'Get-OneNotePageXml'
        'New-OneNotePage'
        'Rename-OneNotePage'
        'Remove-OneNotePage'
        'Move-OneNotePage'
        'Set-OneNotePageXml'

        # Content authoring (text, headings, lists, to-dos, tables, images)
        'Add-OneNoteParagraph'
        'Add-OneNoteHeading'
        'Add-OneNoteBulletList'
        'Add-OneNoteTodo'
        'Get-OneNoteTodo'
        'Add-OneNoteTable'
        'Add-OneNoteImage'

        # Search, Metadata & Export
        'Find-OneNotePage'
        'Find-OneNoteMeta'
        'Set-OneNotePageMeta'
        'Export-OneNoteToPdf'
        'Export-OneNoteToWord'
        'Export-OneNoteObject'

        # Navigation & Hyperlinks
        'Show-OneNoteObject'
        'Get-OneNoteHyperlink'
        'Get-OneNoteWebHyperlink'
    )

    CmdletsToExport      = @()
    VariablesToExport    = @()
    AliasesToExport      = @()
}
