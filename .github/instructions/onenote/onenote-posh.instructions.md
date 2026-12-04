---
description: "Use when the user mentions OneNote, OneNotePOSH, notebooks/sections/pages, or PowerShell COM automation for Microsoft OneNote."
---
# OneNotePOSH Module

When working with Microsoft OneNote Desktop notebooks, import the PowerShell module:

```powershell
$poshPath = if ($env:ONENOTEPOSH_PATH) { $env:ONENOTEPOSH_PATH } else { "K:\Workgrp\PERSONAL SHARE\Colozzi\Access Agent\MSOneNote-agent\OneNotePOSH\OneNotePOSH.psd1" }
if (-not (Get-Module OneNotePOSH)) { Import-Module $poshPath }
```

This module provides **42** PowerShell functions for full Microsoft OneNote Desktop COM automation across 7 categories: Application, Notebooks & Section Groups, Sections & Hierarchy, Pages, Content Authoring, Search/Metadata/Export, and Navigation/Hyperlinks. It works natively in both **PowerShell 7+** and **Windows PowerShell 5.1** via an embedded `[ComImport]` `IApplication` interface. Use `-AsJson` on any function for structured output.

## Key Guardrails

- **Never quits OneNote:** `Close-OneNoteSession` releases the COM reference without closing the user's OneNote window.
- **Prefer high-level content cmdlets** (`Add-OneNoteParagraph`, `Add-OneNoteHeading`, `Add-OneNoteBulletList`, `Add-OneNoteTodo`, `Add-OneNoteTable`, `Add-OneNoteImage`) over hand-editing raw OneNote XML.
- **Confirm destructive operations:** `Remove-OneNotePage`, `Remove-OneNoteSection`, and `Merge-OneNoteSection` use `ConfirmImpact = 'High'`.
- **Search indexing:** Pass `-IncludeUnindexed` to `Find-OneNotePage` / `Find-OneNoteMeta` when searching newly created pages.
