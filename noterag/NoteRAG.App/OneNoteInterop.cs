using System;
using System.Collections;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace Microsoft.Office.Interop.OneNote
{
    public enum HierarchyScope
    {
        hsSelf = 0,
        hsChildren = 1,
        hsNotebooks = 2,
        hsSections = 3,
        hsPages = 4
    }

    public enum XMLSchema
    {
        xs2007 = 0,
        xs2010 = 1,
        xs2013 = 2,
        xsCurrent = 2
    }

    public enum PageInfo
    {
        piBasic = 0,
        piBinaryData = 1,
        piSelection = 2,
        piBinaryDataSelection = 3,
        piFileType = 4,
        piBinaryDataFileType = 5,
        piSelectionFileType = 6,
        piAll = 7
    }

    public enum NewPageStyle
    {
        npsDefault = 0,
        npsBlankPageWithTitle = 1,
        npsBlankPageNoTitle = 2
    }

    [ComImport]
    [Guid("8e8304b8-cbd1-44f8-b0e8-89c625b2002e")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface Window
    {
        [DispId(0)] ulong WindowHandle { [MethodImpl(MethodImplOptions.InternalCall)] get; }
        [DispId(1)] string CurrentPageId { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(2)] string CurrentSectionId { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(3)] string CurrentSectionGroupId { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(4)] string CurrentNotebookId { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(9)] [MethodImpl(MethodImplOptions.InternalCall)] void NavigateTo([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyObjectID, [In, MarshalAs(UnmanagedType.BStr)] string bstrObjectID);
        [DispId(10)] bool FullPageView { [MethodImpl(MethodImplOptions.InternalCall)] get; [MethodImpl(MethodImplOptions.InternalCall)] set; }
        [DispId(11)] bool Active { [MethodImpl(MethodImplOptions.InternalCall)] get; [MethodImpl(MethodImplOptions.InternalCall)] set; }
    }

    [ComImport]
    [Guid("6d4b9c3e-cc05-493f-85e2-43d1006df96a")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface Windows : IEnumerable
    {
        [DispId(0)] Window this[[In] uint Index] { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.Interface)] get; }
        [DispId(1)] uint Count { [MethodImpl(MethodImplOptions.InternalCall)] get; }
        [DispId(-4)] [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.CustomMarshaler, MarshalTypeRef = typeof(System.Runtime.InteropServices.CustomMarshalers.EnumeratorToEnumVariantMarshaler))] new IEnumerator GetEnumerator();
        [DispId(3)] Window CurrentWindow { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.Interface)] get; }
    }

    [ComImport]
    [Guid("452ac71a-b655-4967-a208-a4cc39dd7949")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IApplicationCOM
    {
        [DispId(1610743808)] [MethodImpl(MethodImplOptions.InternalCall)] void GetHierarchy([In, MarshalAs(UnmanagedType.BStr)] string bstrStartNodeID, [In] HierarchyScope hsScope, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrHierarchyXmlOut, [In] XMLSchema xsSchema);
        [DispId(1610743809)] [MethodImpl(MethodImplOptions.InternalCall)] void UpdateHierarchy([In, MarshalAs(UnmanagedType.BStr)] string bstrChangesXmlIn, [In] XMLSchema xsSchema);
        [DispId(1610743810)] [MethodImpl(MethodImplOptions.InternalCall)] void OpenHierarchy([In, MarshalAs(UnmanagedType.BStr)] string bstrPath, [In, MarshalAs(UnmanagedType.BStr)] string bstrRelativeToObjectID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrObjectID, [In] int cftIfNotExist);
        [DispId(1610743811)] [MethodImpl(MethodImplOptions.InternalCall)] void DeleteHierarchy([In, MarshalAs(UnmanagedType.BStr)] string bstrObjectID, [In] DateTime dateExpectedLastModified, [In] bool deletePermanently);
        [DispId(1610743812)] [MethodImpl(MethodImplOptions.InternalCall)] void CreateNewPage([In, MarshalAs(UnmanagedType.BStr)] string bstrSectionID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrPageID, [In] NewPageStyle npsNewPageStyle);
        [DispId(1610743813)] [MethodImpl(MethodImplOptions.InternalCall)] void CloseNotebook([In, MarshalAs(UnmanagedType.BStr)] string bstrNotebookID, [In] bool force);
        [DispId(1610743814)] [MethodImpl(MethodImplOptions.InternalCall)] void GetHierarchyParent([In, MarshalAs(UnmanagedType.BStr)] string bstrObjectID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrParentID);
        [DispId(1610743815)] [MethodImpl(MethodImplOptions.InternalCall)] void GetPageContent([In, MarshalAs(UnmanagedType.BStr)] string bstrPageID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrPageXmlOut, [In] PageInfo pageInfoToExport, [In] XMLSchema xsSchema);
        [DispId(1610743816)] [MethodImpl(MethodImplOptions.InternalCall)] void UpdatePageContent([In, MarshalAs(UnmanagedType.BStr)] string bstrPageChangesXmlIn, [In] DateTime dateExpectedLastModified, [In] XMLSchema xsSchema, [In] bool force);
        [DispId(1610743817)] [MethodImpl(MethodImplOptions.InternalCall)] void GetBinaryPageContent([In, MarshalAs(UnmanagedType.BStr)] string bstrPageID, [In, MarshalAs(UnmanagedType.BStr)] string bstrCallbackID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrBinaryObjectB64Out);
        [DispId(1610743818)] [MethodImpl(MethodImplOptions.InternalCall)] void DeletePageContent([In, MarshalAs(UnmanagedType.BStr)] string bstrPageID, [In, MarshalAs(UnmanagedType.BStr)] string bstrObjectID, [In] DateTime dateExpectedLastModified, [In] bool force);
        [DispId(1610743819)] [MethodImpl(MethodImplOptions.InternalCall)] void NavigateTo([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyObjectID, [In, MarshalAs(UnmanagedType.BStr)] string bstrObjectID, [In] bool fNewWindow);
        [DispId(1610743820)] [MethodImpl(MethodImplOptions.InternalCall)] void NavigateToUrl([In, MarshalAs(UnmanagedType.BStr)] string bstrUrl, [In] bool fNewWindow);
        [DispId(1610743821)] [MethodImpl(MethodImplOptions.InternalCall)] void Publish([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyID, [In, MarshalAs(UnmanagedType.BStr)] string bstrTargetFilePath, [In] int pfPublishFormat, [In, MarshalAs(UnmanagedType.BStr)] string bstrCLSIDofExporter);
        [DispId(1610743822)] [MethodImpl(MethodImplOptions.InternalCall)] void OpenPackage([In, MarshalAs(UnmanagedType.BStr)] string bstrPathPackage, [In, MarshalAs(UnmanagedType.BStr)] string bstrPathDest, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrPathOut);
        [DispId(1610743823)] [MethodImpl(MethodImplOptions.InternalCall)] void GetHyperlinkToObject([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyID, [In, MarshalAs(UnmanagedType.BStr)] string bstrPageContentObjectID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrHyperlinkOut);
        [DispId(1610743824)] [MethodImpl(MethodImplOptions.InternalCall)] void FindPages([In, MarshalAs(UnmanagedType.BStr)] string bstrStartNodeID, [In, MarshalAs(UnmanagedType.BStr)] string bstrSearchString, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrHierarchyXmlOut, [In] bool fIncludeUnindexedPages, [In] bool fDisplay, [In] XMLSchema xsSchema);
        [DispId(1610743825)] [MethodImpl(MethodImplOptions.InternalCall)] void FindMeta([In, MarshalAs(UnmanagedType.BStr)] string bstrStartNodeID, [In, MarshalAs(UnmanagedType.BStr)] string bstrSearchStringName, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrHierarchyXmlOut, [In] bool fIncludeUnindexedPages, [In] XMLSchema xsSchema);
        [DispId(1610743826)] [MethodImpl(MethodImplOptions.InternalCall)] void GetSpecialLocation([In] int slToGet, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrSpecialLocationPath);
        [DispId(1610743827)] [MethodImpl(MethodImplOptions.InternalCall)] void MergeFiles([In, MarshalAs(UnmanagedType.BStr)] string bstrBaseFile, [In, MarshalAs(UnmanagedType.BStr)] string bstrClientFile, [In, MarshalAs(UnmanagedType.BStr)] string bstrServerFile, [In, MarshalAs(UnmanagedType.BStr)] string bstrTargetFile);
        [DispId(1610743828)] [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.Interface)] object QuickFiling();
        [DispId(1610743829)] [MethodImpl(MethodImplOptions.InternalCall)] void SyncHierarchy([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyID);
        [DispId(1610743830)] [MethodImpl(MethodImplOptions.InternalCall)] void SetFilingLocation([In] int flToSet, [In] int fltToSet, [In, MarshalAs(UnmanagedType.BStr)] string bstrFilingSectionID);
        [DispId(100)] Windows Windows { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.Interface)] get; }
        [DispId(102)] bool Dummy1 { [MethodImpl(MethodImplOptions.InternalCall)] get; }
        [DispId(1610743833)] [MethodImpl(MethodImplOptions.InternalCall)] void MergeSections([In, MarshalAs(UnmanagedType.BStr)] string bstrSectionSourceId, [In, MarshalAs(UnmanagedType.BStr)] string bstrSectionDestinationId);
        [DispId(104)] object COMAddIns { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(105)] object LanguageSettings { [MethodImpl(MethodImplOptions.InternalCall)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(1610743836)] [MethodImpl(MethodImplOptions.InternalCall)] void GetWebHyperlinkToObject([In, MarshalAs(UnmanagedType.BStr)] string bstrHierarchyID, [In, MarshalAs(UnmanagedType.BStr)] string bstrPageContentObjectID, [Out, MarshalAs(UnmanagedType.BStr)] out string pbstrHyperlinkOut);
    }

    [ComImport]
    [Guid("d7fac39e-7ff1-49aa-98cf-a1ddd316337e")]
    [ClassInterface(ClassInterfaceType.None)]
    public class ApplicationClassCOM
    {
    }

    [ComImport]
    [Guid("452ac71a-b655-4967-a208-a4cc39dd7949")]
    [CoClass(typeof(ApplicationClassCOM))]
    public interface Application : IApplicationCOM
    {
    }
}
