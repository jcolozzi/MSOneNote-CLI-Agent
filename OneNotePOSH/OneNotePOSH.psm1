<#
.SYNOPSIS
    OneNotePOSH - PowerShell Microsoft OneNote Desktop COM Automation

.DESCRIPTION
    Provides COM automation of Microsoft OneNote Desktop (notebooks, section groups,
    sections, pages, structured content, to-do tags, tables, images, search, metadata,
    hyperlinks, and PDF/DOCX/MHT/XPS export). Uses an embedded [ComImport] IApplication
    interface so it works natively in both Windows PowerShell 5.1 and PowerShell 7+
    with no external PIA DLLs required.

.NOTES
    Requires: Windows + Microsoft OneNote Desktop (Microsoft 365 / Office)
    PowerShell: 5.1+ or PowerShell 7+
#>

# ===========================================================================
# COM INTEROP (exact OneNote 15.0 IApplication vtable for PS 5.1 + PS 7+)
# ===========================================================================

if (-not ([System.Management.Automation.PSTypeName]'OneNotePoshInterop.IOneNoteApp').Type) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace OneNotePoshInterop
{
    [ComImport]
    [Guid("452AC71A-B655-4967-A208-A4CC39DD7949")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IOneNoteApp
    {
        void GetHierarchy(string bstrStartNodeID, int hsScope, out string pbstrHierarchyXmlOut, int xsSchema);
        void UpdateHierarchy(string bstrChangesXmlIn, int xsSchema);
        void OpenHierarchy(string bstrPath, string bstrRelativeToObjectID, out string pbstrObjectID, int cftIfNotExist);
        void DeleteHierarchy(string bstrObjectID, DateTime dateExpectedLastModified, bool deletePermanently);
        void CreateNewPage(string bstrSectionID, out string pbstrPageID, int npsNewPageStyle);
        void CloseNotebook(string bstrNotebookID, bool force);
        void GetHierarchyParent(string bstrObjectID, out string pbstrParentID);
        void GetPageContent(string bstrPageID, out string pbstrPageXmlOut, int pageInfoToExport, int xsSchema);
        void UpdatePageContent(string bstrPageChangesXmlIn, DateTime dateExpectedLastModified, int xsSchema, bool force);
        void GetBinaryPageContent(string bstrPageID, string bstrCallbackID, out string pbstrBinaryObjectB64Out);
        void DeletePageContent(string bstrPageID, string bstrObjectID, DateTime dateExpectedLastModified, bool force);
        void NavigateTo(string bstrHierarchyObjectID, string bstrObjectID, bool fNewWindow);
        void NavigateToUrl(string bstrUrl, bool fNewWindow);
        void Publish(string bstrHierarchyID, string bstrTargetFilePath, int pfPublishFormat, string bstrCLSIDofExporter);
        void OpenPackage(string bstrPathPackage, string bstrPathDest, out string pbstrPathOut);
        void GetHyperlinkToObject(string bstrHierarchyID, string bstrPageContentObjectID, out string pbstrHyperlinkOut);
        void FindPages(string bstrStartNodeID, string bstrSearchString, out string pbstrHierarchyXmlOut, bool fIncludeUnindexedPages, bool fDisplay, int xsSchema);
        void FindMeta(string bstrStartNodeID, string bstrSearchStringName, out string pbstrHierarchyXmlOut, bool fIncludeUnindexedPages, int xsSchema);
        void GetSpecialLocation(int slToGet, out string pbstrSpecialLocationPath);
        void MergeFiles(string bstrBaseFile, string bstrClientFile, string bstrServerFile, string bstrTargetFile);
        [return: MarshalAs(UnmanagedType.IUnknown)]
        object QuickFiling();
        void SyncHierarchy(string bstrHierarchyID);
        void SetFilingLocation(int flToSet, int fltToSet, string bstrFilingSectionID);
        [return: MarshalAs(UnmanagedType.IUnknown)]
        object get_Windows();
        bool get_Dummy1();
        void MergeSections(string bstrSectionSourceId, string bstrSectionDestinationId);
        [return: MarshalAs(UnmanagedType.IUnknown)]
        object get_COMAddIns();
        [return: MarshalAs(UnmanagedType.IUnknown)]
        object get_LanguageSettings();
        void GetWebHyperlinkToObject(string bstrHierarchyID, string bstrPageContentObjectID, out string pbstrHyperlinkOut);
    }

    public sealed class OneNoteClient : IDisposable
    {
        private IOneNoteApp _app;

        public OneNoteClient()
        {
            var t = Type.GetTypeFromProgID("OneNote.Application");
            if (t == null)
                throw new InvalidOperationException("OneNote.Application COM ProgID is not registered. Is Microsoft OneNote Desktop installed?");
            _app = (IOneNoteApp)Activator.CreateInstance(t);
        }

        public void GetHierarchy(string startNodeId, int scope, out string xmlOut, int schema)
        { _app.GetHierarchy(startNodeId ?? "", scope, out xmlOut, schema); }

        public void UpdateHierarchy(string changesXml, int schema)
        { _app.UpdateHierarchy(changesXml, schema); }

        public void OpenHierarchy(string path, string relativeToId, out string objectId, int createFileType)
        { _app.OpenHierarchy(path, relativeToId ?? "", out objectId, createFileType); }

        public void DeleteHierarchy(string objectId, DateTime expectedLastModified, bool deletePermanently)
        { _app.DeleteHierarchy(objectId, expectedLastModified, deletePermanently); }

        public void CreateNewPage(string sectionId, out string pageId, int newPageStyle)
        { _app.CreateNewPage(sectionId, out pageId, newPageStyle); }

        public void CloseNotebook(string notebookId, bool force)
        { _app.CloseNotebook(notebookId, force); }

        public void GetHierarchyParent(string objectId, out string parentId)
        { _app.GetHierarchyParent(objectId, out parentId); }

        public void GetPageContent(string pageId, out string pageXmlOut, int pageInfo, int schema)
        { _app.GetPageContent(pageId, out pageXmlOut, pageInfo, schema); }

        public void UpdatePageContent(string pageChangesXml, DateTime expectedLastModified, int schema, bool force)
        { _app.UpdatePageContent(pageChangesXml, expectedLastModified, schema, force); }

        public void GetBinaryPageContent(string pageId, string callbackId, out string b64Out)
        { _app.GetBinaryPageContent(pageId, callbackId, out b64Out); }

        public void DeletePageContent(string pageId, string objectId, DateTime expectedLastModified, bool force)
        { _app.DeletePageContent(pageId, objectId, expectedLastModified, force); }

        public void NavigateTo(string hierarchyObjectId, string objectId, bool newWindow)
        { _app.NavigateTo(hierarchyObjectId, objectId ?? "", newWindow); }

        public void NavigateToUrl(string url, bool newWindow)
        { _app.NavigateToUrl(url, newWindow); }

        public void Publish(string hierarchyId, string targetFilePath, int publishFormat, string clsidExporter)
        { _app.Publish(hierarchyId, targetFilePath, publishFormat, clsidExporter ?? ""); }

        public void GetHyperlinkToObject(string hierarchyId, string pageContentObjectId, out string hyperlinkOut)
        { _app.GetHyperlinkToObject(hierarchyId, pageContentObjectId ?? "", out hyperlinkOut); }

        public void GetWebHyperlinkToObject(string hierarchyId, string pageContentObjectId, out string hyperlinkOut)
        { _app.GetWebHyperlinkToObject(hierarchyId, pageContentObjectId ?? "", out hyperlinkOut); }

        public void FindPages(string startNodeId, string searchString, out string xmlOut, bool includeUnindexed, bool display, int schema)
        { _app.FindPages(startNodeId ?? "", searchString, out xmlOut, includeUnindexed, display, schema); }

        public void FindMeta(string startNodeId, string searchStringName, out string xmlOut, bool includeUnindexed, int schema)
        { _app.FindMeta(startNodeId ?? "", searchStringName, out xmlOut, includeUnindexed, schema); }

        public void GetSpecialLocation(int slToGet, out string pathOut)
        { _app.GetSpecialLocation(slToGet, out pathOut); }

        public void SyncHierarchy(string hierarchyId)
        { _app.SyncHierarchy(hierarchyId); }

        public void MergeSections(string sourceSectionId, string destinationSectionId)
        { _app.MergeSections(sourceSectionId, destinationSectionId); }

        public void Dispose()
        {
            if (_app != null)
            {
                try { Marshal.ReleaseComObject(_app); } catch {}
                _app = null;
            }
        }
    }

    public static class OneNoteFactory
    {
        public static OneNoteClient Create() { return new OneNoteClient(); }
    }
}
'@
}

# ===========================================================================
# CONSTANTS & ENUM MAPS
# ===========================================================================

# HierarchyScope
$script:ON_SCOPE = @{
    self      = 0  # hsSelf
    children  = 1  # hsChildren
    notebooks = 2  # hsNotebooks
    sections  = 3  # hsSections
    pages     = 4  # hsPages
}

# CreateFileType (for OpenHierarchy)
$script:ON_CREATE_TYPE = @{
    none     = 0  # cftNone
    notebook = 1  # cftNotebook
    folder   = 2  # cftFolder (section group)
    section  = 3  # cftSection
}

# NewPageStyle
$script:ON_NEW_PAGE_STYLE = @{
    default             = 0  # npsDefault
    blankWithTitle      = 1  # npsBlankPageWithTitle
    blankNoTitle        = 2  # npsBlankPageNoTitle
}

# PageInfo (GetPageContent flags)
$script:ON_PAGE_INFO = @{
    basic           = 0  # piBasic
    binaryData      = 1  # piBinaryData
    selection       = 2  # piSelection
    binarySelection = 3  # piBinaryDataSelection
    fileType        = 4  # piFileType
    all             = 7  # piAll
}

# PublishFormat
$script:ON_PUBLISH_FORMAT = @{
    onenote     = 0  # pfOneNote
    onepkg      = 1  # pfOneNotePackage
    mht         = 2  # pfMHTML
    pdf         = 3  # pfPDF
    xps         = 4  # pfXPS
    doc         = 5  # pfWord (legacy .doc)
    docx        = 5  # pfWord (.docx/.doc determined by extension in OneNote)
    emf         = 6  # pfEMF
    html        = 7  # pfHTML
    onenote2007 = 8  # pfOneNote2007
}

# SpecialLocation
$script:ON_SPECIAL_LOCATION = @{
    backupFolder       = 0  # slBackupFolder
    unfiledNotes       = 1  # slUnfiledNotesSection
    defaultNotebook    = 2  # slDefaultNotebookFolder
}

# XMLSchema (xs2013 = 2, xsCurrent = 2)
$script:ON_SCHEMA_CURRENT = 2
$script:ON_XML_NS = 'http://schemas.microsoft.com/office/onenote/2013/onenote'

# ===========================================================================
# SESSION STATE
# ===========================================================================

$script:OneNoteSession = @{
    App = $null
}

# ===========================================================================
# DOT-SOURCE ALL SUB-FILES
# ===========================================================================

foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Private\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Public\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

# ===========================================================================
# CLEANUP ON MODULE REMOVE / EXIT (Never quits user's OneNote)
# ===========================================================================

$ExecutionContext.SessionState.Module.OnRemove = {
    Disconnect-OneNoteSession
    Get-EventSubscriber -SourceIdentifier 'PowerShell.Exiting' -ErrorAction SilentlyContinue |
        Where-Object { $_.Action.Module -and $_.Action.Module.Name -eq 'OneNotePOSH' } |
        Unregister-Event -ErrorAction SilentlyContinue
}

Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
    $mod = Get-Module -Name OneNotePOSH
    if ($null -ne $mod) {
        $mod.Invoke({ Disconnect-OneNoteSession }) | Out-Null
    }
} | Out-Null

Write-Host 'OneNotePOSH module loaded. Use Close-OneNoteSession to release COM when done.' -ForegroundColor Cyan
