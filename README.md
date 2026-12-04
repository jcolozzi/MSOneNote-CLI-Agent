# MSOneNote-CLI-Agent (`OneNotePOSH`)

PowerShell COM automation module (**42 public functions**) and Copilot CLI/VS Code agent for **Microsoft OneNote Desktop**.

Uses an embedded `[ComImport]` `IApplication` interface so it runs **natively in both PowerShell 7+ and Windows PowerShell 5.1** with no external PIA DLLs or MCP server required.

## Quick Start

```powershell
Import-Module .\OneNotePOSH\OneNotePOSH.psd1
Get-OneNoteApplicationInfo -AsJson
Get-OneNoteNotebook -AsJson
Close-OneNoteSession
```

## Capabilities

- **Application (4):** `Get-OneNoteApplicationInfo`, `Get-OneNoteSpecialLocation`, `Get-OneNoteTip`, `Close-OneNoteSession`
- **Notebooks & Section Groups (7):** `Get-OneNoteNotebook`, `Open-OneNoteNotebook`, `New-OneNoteNotebook`, `Close-OneNoteNotebook`, `Sync-OneNoteHierarchy`, `Get-OneNoteSectionGroup`, `New-OneNoteSectionGroup`
- **Sections & Hierarchy (7):** `Get-OneNoteSection`, `New-OneNoteSection`, `Rename-OneNoteSection`, `Remove-OneNoteSection`, `Merge-OneNoteSection`, `Get-OneNoteHierarchy`, `Get-OneNoteParent`
- **Pages (8):** `Get-OneNotePage`, `Get-OneNotePageContent`, `Get-OneNotePageXml`, `New-OneNotePage`, `Rename-OneNotePage`, `Remove-OneNotePage`, `Move-OneNotePage`, `Set-OneNotePageXml`
- **Content Authoring (7):** `Add-OneNoteParagraph`, `Add-OneNoteHeading`, `Add-OneNoteBulletList`, `Add-OneNoteTodo`, `Get-OneNoteTodo`, `Add-OneNoteTable`, `Add-OneNoteImage`
- **Search, Metadata & Export (6):** `Find-OneNotePage`, `Find-OneNoteMeta`, `Set-OneNotePageMeta`, `Export-OneNoteToPdf`, `Export-OneNoteToWord`, `Export-OneNoteObject`
- **Navigation & Hyperlinks (3):** `Show-OneNoteObject`, `Get-OneNoteHyperlink`, `Get-OneNoteWebHyperlink`

## Running Tests

```powershell
Invoke-Pester -Path .\Tests\OneNotePOSH.Module.Tests.ps1, .\Tests\AgentDocs.Tests.ps1
```
