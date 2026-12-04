---
name: onenote-xml-conventions
description: Guidelines and guardrails for reading and mutating OneNote 2013 XML via Get-OneNotePageXml and Set-OneNotePageXml when high-level OneNotePOSH content cmdlets are not sufficient.
---

# OneNote 2013 XML Conventions

Load this skill only when you need to inspect or modify raw OneNote XML via `Get-OneNotePageXml` / `Set-OneNotePageXml`. For standard authoring (paragraphs, headings, bullets, to-dos, tables, images), prefer the high-level `Add-OneNote*` cmdlets instead.

## Core Rules

1. **Always use the 2013 XML namespace:**
   `xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote"`
2. **Round-trip existing XML:** Always fetch the current page XML with `Get-OneNotePageXml -PageId $id` before modifying, preserving the `<one:Page ID="...">` attribute and existing `objectID` values on unmodified elements.
3. **Wrap text inside `<![CDATA[...]]>`:** Inside `<one:T>`, HTML-encode special characters (`&`, `<`, `>`) and place content inside a CDATA section so OneNote parses inline `<span>` styling cleanly.
4. **Element order matters in `<one:Page>`:**
   - `<one:TagDef>` and `<one:QuickStyleDef>` and `<one:Meta>` elements must appear **before** `<one:Title>` and `<one:Outline>`.
   - Placing `<one:TagDef>` after `<one:Outline>` causes `UpdatePageContent` to throw `hrInvalidXML` (`0x80042001`).
5. **Tables require `<one:Columns>`:** Every `<one:Table>` must declare `<one:Columns>` with one `<one:Column index="N" width="..."/>` per column before `<one:Row>` elements.
6. **Verify after writing:** Always call `Get-OneNotePageContent -PageId $id -AsJson` after `Set-OneNotePageXml` to confirm OneNote accepted and rendered the update.
