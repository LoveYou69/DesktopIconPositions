' Desktop Icon Positions
' Saves and restores the positions of the icons on the Windows desktop.
' Build with build.bat (uses the VB compiler that ships with Windows, no installation needed).

Option Explicit On
Option Strict Off
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Imaging
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Web.Script.Serialization
Imports System.Windows.Forms
Imports Microsoft.Win32

' =====================================================================
'  Entry point
' =====================================================================
Friend Module Program
    <STAThread>
    Public Sub Main(ByVal args As String())
        AddHandler AppDomain.CurrentDomain.UnhandledException, Sub(s As Object, e As UnhandledExceptionEventArgs)
                                                                   ErrorLog.Write("Fatal error", TryCast(e.ExceptionObject, Exception))
                                                               End Sub
        Native.SetProcessDPIAware()   ' fallback: the manifest normally does this before the program starts
        For Each a As String In args
            If String.Equals(a, "/auto", StringComparison.OrdinalIgnoreCase) Then
                Try
                    AutoBackup.Run()
                Catch ex As Exception
                    ErrorLog.Write("Automatic backup failed", ex)
                End Try
                Return
            End If
        Next
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException)
        AddHandler Application.ThreadException, Sub(s As Object, e As System.Threading.ThreadExceptionEventArgs)
                                                    ErrorLog.Write("Unhandled error", e.Exception)
                                                    MessageBox.Show(e.Exception.Message & vbLf & vbLf & Loc.T("errLogHint", ErrorLog.LogPath), Loc.T("errTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                                                End Sub
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        AppSettings.Load()
        Theme.Resolve()
        Application.Run(New MainForm())
    End Sub
End Module

' =====================================================================
'  Native API
' =====================================================================
<StructLayout(LayoutKind.Sequential)>
Friend Structure RECTI
    Public x0 As Integer
    Public y0 As Integer
    Public x1 As Integer
    Public y1 As Integer
End Structure

<StructLayout(LayoutKind.Sequential)>
Friend Structure POINTI
    Public x As Integer
    Public y As Integer
End Structure

<ComImport(), Guid("6D5140C1-7436-11CE-8034-00AA006009FA"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IServiceProviderCom
    <PreserveSig()>
    Function QueryService(ByRef guidService As Guid, ByRef riid As Guid, <MarshalAs(UnmanagedType.IUnknown)> ByRef ppvObject As Object) As Integer
End Interface

' Only QueryActiveShellView is used; the other methods are placeholders that keep the vtable order right
<ComImport(), Guid("000214E2-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IShellBrowserCom
    <PreserveSig()> Function GetWindow() As Integer
    <PreserveSig()> Function ContextSensitiveHelp() As Integer
    <PreserveSig()> Function InsertMenusSB() As Integer
    <PreserveSig()> Function SetMenuSB() As Integer
    <PreserveSig()> Function RemoveMenusSB() As Integer
    <PreserveSig()> Function SetStatusTextSB() As Integer
    <PreserveSig()> Function EnableModelessSB() As Integer
    <PreserveSig()> Function TranslateAcceleratorSB() As Integer
    <PreserveSig()> Function BrowseObject() As Integer
    <PreserveSig()> Function GetViewStateStream() As Integer
    <PreserveSig()> Function GetControlWindow() As Integer
    <PreserveSig()> Function SendControlMsg() As Integer
    <PreserveSig()>
    Function QueryActiveShellView(<MarshalAs(UnmanagedType.IUnknown)> ByRef ppshv As Object) As Integer
End Interface

<ComImport(), Guid("CDE725B0-CCC9-4519-917E-325D72FAB4CE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IFolderViewCom
    <PreserveSig()> Function GetCurrentViewMode(ByRef pViewMode As Integer) As Integer
    <PreserveSig()> Function SetCurrentViewMode(ByVal viewMode As Integer) As Integer
    <PreserveSig()> Function GetFolder(ByRef riid As Guid, <MarshalAs(UnmanagedType.IUnknown)> ByRef ppv As Object) As Integer
    <PreserveSig()> Function Item(ByVal iItemIndex As Integer, ByRef ppidl As IntPtr) As Integer
    <PreserveSig()> Function ItemCount(ByVal uFlags As UInteger, ByRef pcItems As Integer) As Integer
    <PreserveSig()> Function Items(ByVal uFlags As UInteger, ByRef riid As Guid, <MarshalAs(UnmanagedType.IUnknown)> ByRef ppv As Object) As Integer
    <PreserveSig()> Function GetSelectionMarkedItem(ByRef piItem As Integer) As Integer
    <PreserveSig()> Function GetFocusedItem(ByRef piItem As Integer) As Integer
    <PreserveSig()> Function GetItemPosition(ByVal pidl As IntPtr, ByRef ppt As POINTI) As Integer
    <PreserveSig()> Function GetSpacing(ByRef ppt As POINTI) As Integer
    <PreserveSig()> Function GetDefaultSpacing(ByRef ppt As POINTI) As Integer
    <PreserveSig()> Function GetAutoArrange() As Integer
    <PreserveSig()> Function SelectItem(ByVal iItem As Integer, ByVal dwFlags As UInteger) As Integer
    <PreserveSig()>
    Function SelectAndPositionItems(ByVal cidl As UInteger, <MarshalAs(UnmanagedType.LPArray, SizeParamIndex:=0)> ByVal apidl As IntPtr(), <MarshalAs(UnmanagedType.LPArray, SizeParamIndex:=0)> ByVal apt As POINTI(), ByVal dwFlags As UInteger) As Integer
End Interface

' Only GetViewModeAndIconSize is used; the other methods keep the vtable order right
<ComImport(), Guid("1AF3A467-214F-4298-908E-06B03E0B39F9"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IFolderView2Com
    Inherits IFolderViewCom
    <PreserveSig()> Function SetGroupBy() As Integer
    <PreserveSig()> Function GetGroupBy() As Integer
    <PreserveSig()> Function SetViewProperty() As Integer
    <PreserveSig()> Function GetViewProperty() As Integer
    <PreserveSig()> Function SetTileViewProperties() As Integer
    <PreserveSig()> Function SetExtendedTileViewProperties() As Integer
    <PreserveSig()> Function SetText() As Integer
    <PreserveSig()> Function SetCurrentFolderFlags() As Integer
    <PreserveSig()> Function GetCurrentFolderFlags() As Integer
    <PreserveSig()> Function GetSortColumnCount() As Integer
    <PreserveSig()> Function SetSortColumns() As Integer
    <PreserveSig()> Function GetSortColumns() As Integer
    <PreserveSig()> Function GetItem() As Integer
    <PreserveSig()> Function GetVisibleItem() As Integer
    <PreserveSig()> Function GetSelectedItem() As Integer
    <PreserveSig()> Function GetSelection() As Integer
    <PreserveSig()> Function GetSelectionState() As Integer
    <PreserveSig()> Function InvokeVerbOnSelection() As Integer
    <PreserveSig()> Function SetViewModeAndIconSize() As Integer
    <PreserveSig()> Function GetViewModeAndIconSize(ByRef pfvm As Integer, ByRef piImageSize As Integer) As Integer
End Interface

<StructLayout(LayoutKind.Sequential)>
Friend Structure SIZEI
    Public cx As Integer
    Public cy As Integer
End Structure

<ComImport(), Guid("BCC18B79-BA16-442F-80C4-8A59C30C463B"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IShellItemImageFactory
    <PreserveSig()>
    Function GetImage(ByVal size As SIZEI, ByVal flags As Integer, ByRef phbm As IntPtr) As Integer
End Interface

Friend Module Native
    Declare Function SetProcessDPIAware Lib "user32.dll" () As Boolean
    Declare Function DestroyIcon Lib "user32.dll" (ByVal h As IntPtr) As Boolean
    Declare Function SHGetImageList Lib "shell32.dll" (ByVal which As Integer, ByRef riid As Guid, ByRef ppv As IntPtr) As Integer
    Declare Function ImageList_GetIcon Lib "comctl32.dll" (ByVal himl As IntPtr, ByVal idx As Integer, ByVal flags As Integer) As IntPtr
    Declare Unicode Function SHParseDisplayName Lib "shell32.dll" (ByVal name As String, ByVal bc As IntPtr, ByRef pidl As IntPtr, ByVal attrIn As UInteger, ByRef attrOut As UInteger) As Integer
    Declare Unicode Function SHGetFileInfo Lib "shell32.dll" Alias "SHGetFileInfoW" (ByVal pidl As IntPtr, ByVal attrs As UInteger, ByRef fi As SHFILEINFO, ByVal cb As UInteger, ByVal flags As UInteger) As IntPtr
    Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal p As IntPtr)
    Declare Unicode Function SHGetFileInfoPath Lib "shell32.dll" Alias "SHGetFileInfoW" (ByVal path As String, ByVal attrs As UInteger, ByRef fi As SHFILEINFO, ByVal cb As UInteger, ByVal flags As UInteger) As IntPtr
    Declare Unicode Function SHCreateItemFromParsingName Lib "shell32.dll" (ByVal path As String, ByVal pbc As IntPtr, ByRef riid As Guid, ByRef ppv As IntPtr) As Integer
    Declare Function DeleteObject Lib "gdi32.dll" (ByVal h As IntPtr) As Boolean
    Declare Function SetThreadDpiAwarenessContext Lib "user32.dll" (ByVal ctx As IntPtr) As IntPtr
    Declare Unicode Function SendMessageStr Lib "user32.dll" Alias "SendMessageW" (ByVal hWnd As IntPtr, ByVal msg As Integer, ByVal wParam As IntPtr, ByVal lParam As String) As IntPtr
    Declare Function GetSystemMetrics Lib "user32.dll" (ByVal index As Integer) As Integer
    Declare Function SystemParametersInfo Lib "user32.dll" Alias "SystemParametersInfoW" (ByVal action As Integer, ByVal param As Integer, ByRef rc As RECTI, ByVal winIni As Integer) As Integer
    Declare Function MonitorFromWindow Lib "user32.dll" (ByVal hwnd As IntPtr, ByVal flags As UInteger) As IntPtr
    Declare Function GetDpiForMonitor Lib "shcore.dll" (ByVal hMonitor As IntPtr, ByVal dpiType As Integer, ByRef dpiX As UInteger, ByRef dpiY As UInteger) As Integer
    Declare Unicode Function SetWindowTheme Lib "uxtheme.dll" (ByVal hWnd As IntPtr, ByVal appName As String, ByVal idList As String) As Integer
    Declare Function SHGetNameFromIDList Lib "shell32.dll" (ByVal pidl As IntPtr, ByVal sigdnName As Integer, ByRef ppszName As IntPtr) As Integer
    Declare Function DwmSetWindowAttribute Lib "dwmapi.dll" (ByVal hwnd As IntPtr, ByVal attr As Integer, ByRef value As Integer, ByVal size As Integer) As Integer

    <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Unicode)>
    Friend Structure SHFILEINFO
        Public hIcon As IntPtr
        Public iIcon As Integer
        Public dwAttributes As UInteger
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=260)> Public szDisplayName As String
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=80)> Public szTypeName As String
    End Structure
End Module

' =====================================================================
'  Texts (English / Greek)
' =====================================================================
Friend NotInheritable Class Loc
    Public Shared Lang As String = "en"
    Private Shared ReadOnly EN As New Dictionary(Of String, String)
    Private Shared ReadOnly EL As New Dictionary(Of String, String)

    Shared Sub New()
        EN("title") = "Desktop Icon Positions"
        EN("info") = "Icons on desktop: {0}  |  Resolution: {1}  |  Scale: {2}%"
        EN("infoErr") = "Could not read the desktop."
        EN("btnBackup") = "Save positions"
        EN("btnRestore") = "Restore selected"
        EN("btnBrowse") = "Restore from file..."
        EN("btnFolder") = "Open folder"
        EN("btnDelete") = "Delete selected"
        EN("btnZoom") = "Enlarge preview"
        EN("colCount") = "Icons"
        EN("dpiWarn") = vbLf & vbLf & "Warning: this backup was made at {0}% display scale, but the current scale is {1}%. Positions are in pixels, so icons may not line up with the grid."
        EN("logFolder") = "Backup folder: {0}"
        EN("logSaved") = "Saved {0} icons: {1}"
        EN("logRestore") = "Restored: {0} icons moved.{1}"
        EN("logMissing") = " ({0} icons from the backup are no longer on the desktop.)"
        EN("logDeleted") = "Deleted: {0}"
        EN("logError") = "ERROR: {0}"
        EN("errTitle") = "Error"
        EN("noIcons") = "No icons were found on the desktop."
        EN("autoArr") = "'Auto arrange icons' is turned on. Right-click the desktop > View > Auto arrange icons (it must be unchecked) and try again."
        EN("resWarn") = vbLf & vbLf & "Warning: this backup was made at resolution {0}, but the current resolution is {1}."
        EN("restoreT") = "Restore"
        EN("selectFirst") = "Select a backup from the list first."
        EN("filter") = "Position files (*.json)|*.json"
        EN("delConfirm") = "Delete {0}?"
        EN("delTitle") = "Delete"
        EN("chkAuto") = "Auto backup at every Windows logon"
        EN("logAutoOn") = "Auto backup at logon enabled."
        EN("logAutoOff") = "Auto backup at logon disabled."
        EN("previewHint") = "Select a backup to see a preview of the desktop."
        EN("previewCap") = "{0}  |  {1} icons  |  {2}"
        EN("chkDiff") = "Show changes vs. current desktop"
        EN("diffSummary") = "{0} will move, {1} unchanged, {2} not on desktop"
        EN("nothingToDo") = "Nothing to restore: all icons are already in these positions."
        EN("tipMoved") = "{0}  (will move)"
        EN("tipMissing") = "{0}  (not on the desktop now)"
        EN("legendMove") = "New position"
        EN("legendFrom") = "Current position"
        EN("legendMissing") = "Not on desktop"
        EN("logIconNotes") = "Icons without an exact picture: {0}"
        EN("errLogHint") = "Details were saved to: {0}"
        EN("errFormat") = "This file is not a backup made by this version of the program."
        EN("errDesktop") = "The desktop could not be read (details in the error log)."
        EN("langTitle") = "Language"
        EN("langExport") = "Export translation template"
        EN("langExported") = "The template was saved to:" & vbLf & "{0}" & vbLf & vbLf & "Copy it, rename it (for example fr.txt), set @code and @name at the top and translate the text after each '='. Keep the file in the same folder: it appears in this list."
        EN("btnOk") = "OK"
        EN("btnCancel") = "Cancel"
        EN("chkAdapt") = "Adjust positions when the resolution or scale differs"
        EN("adaptInfo") = vbLf & vbLf & "The backup was made at {0}. Positions will be adjusted to the current {1}."
        EN("capAdapted") = "adapted from {0}"
        EN("btnAbout") = "About"
        EN("btnSettings") = "⚙ Settings"
        EN("settingsTitle") = "Settings"
        EN("lblTheme") = "Theme"
        EN("optAuto") = "Auto (follows Windows)"
        EN("optDark") = "Dark"
        EN("optLight") = "Light"
        EN("colWhen") = "When"
        EN("colType") = "Type"
        EN("colScreen") = "Screen"
        EN("typeManual") = "Manual"
        EN("typeAuto") = "Automatic"
        EN("typePre") = "Before restore"
        EN("typeImported") = "Imported"
        EN("today") = "Today {0}"
        EN("yesterday") = "Yesterday {0}"
        EN("searchHint") = "Search backups (Ctrl+F)"
        EN("emptyList") = "No backups yet." & vbLf & vbLf & "Press 'Save positions' (Ctrl+S) to make the first one."
        EN("emptyFilter") = "No backups match your search."
        EN("previewEmpty") = "No backups yet. Press 'Save positions' to make the first one."
        EN("bannerRestore") = "Restore {0}? A backup of the current positions is made first."
        EN("btnUndo") = "Undo"
        EN("logUndo") = "Undone: {0} icons moved back."
        EN("logImported") = "Imported: {0}"
        EN("statusHistory") = "History"
        EN("historyTitle") = "History"
        EN("aboutTitle") = "About"
        EN("aboutText") = "Desktop Icon Positions {0}" & vbLf & vbLf & "Saves the positions of your desktop icons and restores them when needed." & vbLf & vbLf & "Portable: backups and settings are stored next to the program, in:" & vbLf & "{1}" & vbLf & vbLf & "Error log: {2}"

        EL("title") = "Θέσεις εικονιδίων Desktop"
        EL("info") = "Εικονίδια στην επιφάνεια εργασίας: {0}  |  Ανάλυση: {1}  |  Κλίμακα: {2}%"
        EL("infoErr") = "Σφάλμα ανάγνωσης της επιφάνειας εργασίας."
        EL("btnBackup") = "Αποθήκευση θέσεων"
        EL("btnRestore") = "Επαναφορά επιλεγμένου"
        EL("btnBrowse") = "Επαναφορά από αρχείο..."
        EL("btnFolder") = "Άνοιγμα φακέλου"
        EL("btnDelete") = "Διαγραφή επιλεγμένου"
        EL("btnZoom") = "Μεγέθυνση προεπισκόπησης"
        EL("colCount") = "Εικονίδια"
        EL("dpiWarn") = vbLf & vbLf & "Προσοχή: το backup έγινε με κλίμακα οθόνης {0}%, ενώ τώρα έχεις {1}%. Οι θέσεις είναι σε pixel, οπότε τα εικονίδια μπορεί να μη ευθυγραμμίζονται με το πλέγμα."
        EL("logFolder") = "Φάκελος backup: {0}"
        EL("logSaved") = "Αποθηκεύτηκαν {0} εικονίδια: {1}"
        EL("logRestore") = "Επαναφορά: μετακινήθηκαν {0} εικονίδια.{1}"
        EL("logMissing") = " ({0} του backup δεν υπάρχουν πια στην επιφάνεια εργασίας.)"
        EL("logDeleted") = "Διαγράφηκε: {0}"
        EL("logError") = "ΣΦΑΛΜΑ: {0}"
        EL("errTitle") = "Σφάλμα"
        EL("noIcons") = "Δεν βρέθηκαν εικονίδια στην επιφάνεια εργασίας."
        EL("autoArr") = "Είναι ενεργό το 'Αυτόματη τακτοποίηση εικονιδίων'. Κάνε δεξί κλικ στην επιφάνεια εργασίας > Προβολή > Αυτόματη τακτοποίηση εικονιδίων (να είναι απενεργοποιημένο) και ξαναδοκίμασε."
        EL("resWarn") = vbLf & vbLf & "Προσοχή: το backup είναι από ανάλυση {0}, ενώ τώρα έχεις {1}."
        EL("restoreT") = "Επαναφορά"
        EL("selectFirst") = "Διάλεξε πρώτα ένα backup από τη λίστα."
        EL("filter") = "Αρχεία θέσεων (*.json)|*.json"
        EL("delConfirm") = "Διαγραφή του {0};"
        EL("delTitle") = "Διαγραφή"
        EL("chkAuto") = "Αυτόματο backup σε κάθε σύνδεση στα Windows"
        EL("logAutoOn") = "Ενεργοποιήθηκε το αυτόματο backup στη σύνδεση."
        EL("logAutoOff") = "Απενεργοποιήθηκε το αυτόματο backup στη σύνδεση."
        EL("previewHint") = "Διάλεξε ένα backup για να δεις προεπισκόπηση της επιφάνειας εργασίας."
        EL("previewCap") = "{0}  |  {1} εικονίδια  |  {2}"
        EL("chkDiff") = "Αλλαγές σε σχέση με την τωρινή επιφάνεια"
        EL("diffSummary") = "{0} θα μετακινηθούν, {1} ίδια, {2} δεν υπάρχουν"
        EL("nothingToDo") = "Δεν υπάρχει κάτι να επαναφερθεί: όλα τα εικονίδια είναι ήδη σε αυτές τις θέσεις."
        EL("tipMoved") = "{0}  (θα μετακινηθεί)"
        EL("tipMissing") = "{0}  (δεν υπάρχει τώρα στην επιφάνεια)"
        EL("legendMove") = "Νέα θέση"
        EL("legendFrom") = "Τωρινή θέση"
        EL("legendMissing") = "Δεν υπάρχει τώρα"
        EL("logIconNotes") = "Εικονίδια χωρίς ακριβή εικόνα: {0}"
        EL("errLogHint") = "Οι λεπτομέρειες αποθηκεύτηκαν στο: {0}"
        EL("errFormat") = "Το αρχείο δεν είναι backup αυτής της έκδοσης του προγράμματος."
        EL("errDesktop") = "Η επιφάνεια εργασίας δεν μπόρεσε να διαβαστεί (λεπτομέρειες στο αρχείο σφαλμάτων)."
        EL("langTitle") = "Γλώσσα"
        EL("langExport") = "Εξαγωγή προτύπου μετάφρασης"
        EL("langExported") = "Το πρότυπο αποθηκεύτηκε στο:" & vbLf & "{0}" & vbLf & vbLf & "Αντίγραψέ το, μετονόμασέ το (π.χ. fr.txt), όρισε τα @code και @name στην αρχή και μετάφρασε το κείμενο μετά από κάθε '='. Κράτα το αρχείο στον ίδιο φάκελο: θα εμφανιστεί σε αυτή τη λίστα."
        EL("btnOk") = "OK"
        EL("btnCancel") = "Άκυρο"
        EL("chkAdapt") = "Προσαρμογή θέσεων όταν διαφέρει η ανάλυση ή η κλίμακα"
        EL("adaptInfo") = vbLf & vbLf & "Το backup έγινε σε {0}. Οι θέσεις θα προσαρμοστούν στο τωρινό {1}."
        EL("capAdapted") = "προσαρμοσμένο από {0}"
        EL("btnAbout") = "Σχετικά"
        EL("btnSettings") = "⚙ Ρυθμίσεις"
        EL("settingsTitle") = "Ρυθμίσεις"
        EL("lblTheme") = "Θέμα"
        EL("optAuto") = "Αυτόματο (όπως τα Windows)"
        EL("optDark") = "Σκούρο"
        EL("optLight") = "Φωτεινό"
        EL("colWhen") = "Πότε"
        EL("colType") = "Τύπος"
        EL("colScreen") = "Οθόνη"
        EL("typeManual") = "Χειροκίνητο"
        EL("typeAuto") = "Αυτόματο"
        EL("typePre") = "Πριν την επαναφορά"
        EL("typeImported") = "Εισαγμένο"
        EL("today") = "Σήμερα {0}"
        EL("yesterday") = "Χθες {0}"
        EL("searchHint") = "Αναζήτηση backups (Ctrl+F)"
        EL("emptyList") = "Δεν υπάρχουν backups ακόμα." & vbLf & vbLf & "Πάτα «Αποθήκευση θέσεων» (Ctrl+S) για το πρώτο."
        EL("emptyFilter") = "Κανένα backup δεν ταιριάζει με την αναζήτηση."
        EL("previewEmpty") = "Δεν υπάρχουν backups ακόμα. Πάτα «Αποθήκευση θέσεων» για το πρώτο."
        EL("bannerRestore") = "Επαναφορά από {0}; Πρώτα γίνεται backup των τωρινών θέσεων."
        EL("btnUndo") = "Αναίρεση"
        EL("logUndo") = "Αναίρεση: {0} εικονίδια επέστρεψαν."
        EL("logImported") = "Εισαγωγή: {0}"
        EL("statusHistory") = "Ιστορικό"
        EL("historyTitle") = "Ιστορικό"
        EL("aboutTitle") = "Σχετικά"
        EL("aboutText") = "Desktop Icon Positions {0}" & vbLf & vbLf & "Αποθηκεύει τις θέσεις των εικονιδίων της επιφάνειας εργασίας και τις επαναφέρει όταν χρειάζεται." & vbLf & vbLf & "Φορητό: τα backups και οι ρυθμίσεις αποθηκεύονται δίπλα στο πρόγραμμα, στον φάκελο:" & vbLf & "{1}" & vbLf & vbLf & "Αρχείο σφαλμάτων: {2}"
    End Sub

    ' --- language packs: English and Greek are built in; any other language comes from lang\<code>.txt ---
    Private Shared ReadOnly Packs As Dictionary(Of String, Dictionary(Of String, String)) = MakePacks()
    Private Shared ReadOnly PackNames As Dictionary(Of String, String) = MakeNames()

    Private Shared Function MakePacks() As Dictionary(Of String, Dictionary(Of String, String))
        Dim d As New Dictionary(Of String, Dictionary(Of String, String))(StringComparer.OrdinalIgnoreCase)
        d("en") = EN
        d("el") = EL
        Return d
    End Function

    Private Shared Function MakeNames() As Dictionary(Of String, String)
        Dim d As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        d("en") = "English"
        d("el") = "Ελληνικά"
        Return d
    End Function

    Private Shared Function LangDir() As String
        Return Path.Combine(AppDomain.CurrentDomain.BaseDirectory.TrimEnd("\"c), "lang")
    End Function

    Public Shared Function Has(ByVal code As String) As Boolean
        Return Not String.IsNullOrEmpty(code) AndAlso Packs.ContainsKey(code)
    End Function

    Public Shared Function DisplayName(ByVal code As String) As String
        Dim n As String = Nothing
        If PackNames.TryGetValue(code, n) Then Return n
        Return code
    End Function

    ' English and Greek first, then the others by name
    Public Shared Function Codes() As List(Of String)
        Dim others As New List(Of String)
        For Each c As String In Packs.Keys
            If Not String.Equals(c, "en", StringComparison.OrdinalIgnoreCase) AndAlso Not String.Equals(c, "el", StringComparison.OrdinalIgnoreCase) Then others.Add(c)
        Next
        others.Sort(Function(a, b) String.Compare(DisplayName(a), DisplayName(b), StringComparison.CurrentCultureIgnoreCase))
        Dim r As New List(Of String)
        r.Add("en")
        r.Add("el")
        r.AddRange(others)
        Return r
    End Function

    Public Shared Sub LoadExternal()
        Try
            Dim dir As String = LangDir()
            If Not Directory.Exists(dir) Then Return
            For Each fp As String In Directory.GetFiles(dir, "*.txt")
                If String.Equals(Path.GetFileName(fp), "template.txt", StringComparison.OrdinalIgnoreCase) Then Continue For
                Try
                    ParsePack(fp)
                Catch ex As Exception
                    ErrorLog.Write("Language file could not be read: " & fp, ex)
                End Try
            Next
        Catch
        End Try
    End Sub

    ' Format: "key = text". Lines starting with # are comments. @code and @name describe the language.
    ' In the text: \n = new line, \t = tab, \s = a space, \\ = a backslash.
    Private Shared Sub ParsePack(ByVal fp As String)
        Dim code As String = Nothing
        Dim title As String = Nothing
        Dim entries As New Dictionary(Of String, String)
        For Each raw As String In File.ReadAllLines(fp, Encoding.UTF8)
            Dim line As String = raw.Trim()
            If line.Length = 0 OrElse line.StartsWith("#") Then Continue For
            Dim eq As Integer = line.IndexOf("="c)
            If eq <= 0 Then Continue For
            Dim key As String = line.Substring(0, eq).Trim()
            Dim val As String = Unescape(line.Substring(eq + 1).Trim())
            If key = "@code" Then
                code = val.Trim().ToLowerInvariant()
            ElseIf key = "@name" Then
                title = val
            Else
                entries(key) = val
            End If
        Next
        If String.IsNullOrEmpty(code) OrElse code = "xx" Then Return
        Dim d As Dictionary(Of String, String) = Nothing
        If Not Packs.TryGetValue(code, d) Then
            d = New Dictionary(Of String, String)
            Packs(code) = d
        End If
        For Each kv As KeyValuePair(Of String, String) In entries
            d(kv.Key) = kv.Value
        Next
        If Not String.IsNullOrEmpty(title) Then
            PackNames(code) = title
        ElseIf Not PackNames.ContainsKey(code) Then
            PackNames(code) = code
        End If
    End Sub

    Private Shared Function Unescape(ByVal t As String) As String
        Dim sb As New StringBuilder()
        Dim i As Integer = 0
        While i < t.Length
            Dim c As Char = t(i)
            If c = "\"c AndAlso i + 1 < t.Length Then
                Dim n As Char = t(i + 1)
                If n = "n"c Then
                    sb.Append(vbLf)
                ElseIf n = "t"c Then
                    sb.Append(vbTab)
                ElseIf n = "s"c Then
                    sb.Append(" ")
                ElseIf n = "\"c Then
                    sb.Append("\")
                Else
                    sb.Append(c)
                    sb.Append(n)
                End If
                i += 2
            Else
                sb.Append(c)
                i += 1
            End If
        End While
        Return sb.ToString()
    End Function

    Private Shared Function Escape(ByVal t As String) As String
        Dim r As String = t.Replace("\", "\\").Replace(vbCrLf, "\n").Replace(vbLf, "\n").Replace(vbTab, "\t")
        If r.StartsWith(" ") Then r = "\s" & r.Substring(1)
        If r.EndsWith(" ") Then r = r.Substring(0, r.Length - 1) & "\s"
        Return r
    End Function

    ' Writes all English texts to lang\template.txt, to be copied and translated
    Public Shared Function ExportTemplate() As String
        Dim dir As String = LangDir()
        If Not Directory.Exists(dir) Then Directory.CreateDirectory(dir)
        Dim fp As String = Path.Combine(dir, "template.txt")
        Dim keys As New List(Of String)(EN.Keys)
        keys.Sort(StringComparer.Ordinal)
        Dim sb As New StringBuilder()
        sb.AppendLine("# Desktop Icon Positions - language file")
        sb.AppendLine("# 1. Save a copy of this file as <code>.txt (for example fr.txt) in this folder, as UTF-8.")
        sb.AppendLine("# 2. Set @code and @name below, then translate the text after each '='.")
        sb.AppendLine("# Keep {0}, {1}, ... exactly as they are. \n is a new line, \s is a space at the start or end of a text.")
        sb.AppendLine("# Lines that are missing fall back to English. Lines starting with # are ignored.")
        sb.AppendLine()
        sb.AppendLine("@code = xx")
        sb.AppendLine("@name = Language name")
        sb.AppendLine()
        For Each k As String In keys
            sb.AppendLine(k & " = " & Escape(EN(k)))
        Next
        File.WriteAllText(fp, sb.ToString(), New UTF8Encoding(True))
        Return fp
    End Function

    Public Shared Function T(ByVal key As String, ByVal ParamArray args() As Object) As String
        Dim f As String = Nothing
        Dim d As Dictionary(Of String, String) = Nothing
        Dim found As Boolean = False
        If Packs.TryGetValue(Lang, d) Then found = d.TryGetValue(key, f)
        If Not found Then found = EN.TryGetValue(key, f)
        If Not found Then Return key
        If args IsNot Nothing AndAlso args.Length > 0 Then
            Try
                Return String.Format(f, args)
            Catch ex As FormatException
                Return f      ' a broken {n} in a translation must not stop the program
            End Try
        End If
        Return f
    End Function
End Class

' =====================================================================
'  Data classes and JSON helpers
' =====================================================================
Friend Class IconInfo
    Public Name As String       ' the text under the icon
    Public Path As String       ' parsing path of the item: C:\Users\...\Desktop\a.pdf, or ::{CLSID} for This PC, Recycle Bin...
    Public Pidl As IntPtr = IntPtr.Zero
    Public X As Integer
    Public Y As Integer
    Public Png As String

    ' What identifies the icon: its path, with the desktop folders of this account replaced by a placeholder
    Public ReadOnly Property Key As String
        Get
            Return PathKeys.Normalize(Path)
        End Get
    End Property
End Class

' The same file has a different full path on another account (C:\Users\Other\Desktop\...) or when the
' desktop is moved to OneDrive. The desktop folders are therefore replaced by a placeholder.
Friend NotInheritable Class PathKeys
    Private Shared ReadOnly userDesk As String = SafeFolder(Environment.SpecialFolder.DesktopDirectory)
    Private Shared ReadOnly commonDesk As String = SafeFolder(Environment.SpecialFolder.CommonDesktopDirectory)

    Private Shared Function SafeFolder(ByVal f As Environment.SpecialFolder) As String
        Try
            Return Environment.GetFolderPath(f).TrimEnd("\"c)
        Catch
            Return ""
        End Try
    End Function

    Public Shared Function Normalize(ByVal p As String) As String
        If String.IsNullOrEmpty(p) Then Return p
        If userDesk.Length > 0 AndAlso p.StartsWith(userDesk & "\", StringComparison.OrdinalIgnoreCase) Then Return "<Desktop>" & p.Substring(userDesk.Length)
        If commonDesk.Length > 0 AndAlso p.StartsWith(commonDesk & "\", StringComparison.OrdinalIgnoreCase) Then Return "<PublicDesktop>" & p.Substring(commonDesk.Length)
        Return p
    End Function
End Class

' Finds the icon on the current desktop that corresponds to an icon of a backup: the one with the same path
Friend Class CurIndex
    Private ReadOnly byPath As New Dictionary(Of String, IconInfo)(StringComparer.OrdinalIgnoreCase)
    Public Count As Integer = 0

    Public Sub Build(ByVal icons As List(Of IconInfo))
        For Each c As IconInfo In icons
            If Not byPath.ContainsKey(c.Key) Then byPath(c.Key) = c
        Next
        Count = icons.Count
    End Sub

    Public Function Find(ByVal ic As IconInfo) As IconInfo
        Dim r As IconInfo = Nothing
        byPath.TryGetValue(ic.Key, r)
        Return r
    End Function
End Class

Friend Class BackupData
    Public FilePath As String
    Public Res As String                ' "2560x1440"
    Public Dpi As Integer               ' display DPI: 96 = 100%, 120 = 125%
    Public WorkX As Integer             ' work area: the screen without the taskbar
    Public WorkY As Integer = 0
    Public WorkW As Integer = 0
    Public WorkH As Integer = 0
    Public Adapted As Boolean = False       ' True for the on-the-fly copy whose positions were adjusted to the current screen
    Public AdaptedFrom As String = ""
    Public Created As String
    Public Icons As New List(Of IconInfo)
    Public Layout As LayoutInfo
End Class

Friend Class LayoutInfo
    Public CellW As Integer
    Public CellH As Integer
    Public IconW As Integer
    Public IconH As Integer
    Public IconDX As Integer
    Public IconDY As Integer
    Public LabelDY As Integer
End Class

Friend Class DiffStats
    Public Moved As Integer
    Public Same As Integer
    Public Missing As Integer
End Class

Friend NotInheritable Class Json
    Private Shared ReadOnly serInstance As JavaScriptSerializer = MakeSer()

    Private Shared Function MakeSer() As JavaScriptSerializer
        Dim s As New JavaScriptSerializer()
        s.MaxJsonLength = Integer.MaxValue
        s.RecursionLimit = 100
        Return s
    End Function

    Public Shared Function Ser() As JavaScriptSerializer
        Return serInstance
    End Function

    Public Shared Function ReadObject(ByVal fp As String) As Dictionary(Of String, Object)
        Dim text As String = File.ReadAllText(fp, Encoding.UTF8)
        Return TryCast(Ser().DeserializeObject(text), Dictionary(Of String, Object))
    End Function

    Public Shared Sub WriteObject(ByVal fp As String, ByVal o As Object)
        File.WriteAllText(fp, Ser().Serialize(o), New UTF8Encoding(False))
    End Sub

    Public Shared Function GetInt(ByVal d As Dictionary(Of String, Object), ByVal key As String) As Integer
        If d.ContainsKey(key) AndAlso d(key) IsNot Nothing Then Return Convert.ToInt32(d(key))
        Return 0
    End Function

    Public Shared Function GetStr(ByVal d As Dictionary(Of String, Object), ByVal key As String) As String
        If d.ContainsKey(key) AndAlso d(key) IsNot Nothing Then Return Convert.ToString(d(key))
        Return Nothing
    End Function
End Class

' =====================================================================
'  Files: everything lives next to the program (portable)
' =====================================================================
Friend Class DarkColors
    Inherits ProfessionalColorTable

    Public Overrides ReadOnly Property ToolStripDropDownBackground As Color
        Get
            Return Color.FromArgb(44, 47, 55)
        End Get
    End Property

    Public Overrides ReadOnly Property ImageMarginGradientBegin As Color
        Get
            Return Color.FromArgb(44, 47, 55)
        End Get
    End Property

    Public Overrides ReadOnly Property ImageMarginGradientMiddle As Color
        Get
            Return Color.FromArgb(44, 47, 55)
        End Get
    End Property

    Public Overrides ReadOnly Property ImageMarginGradientEnd As Color
        Get
            Return Color.FromArgb(44, 47, 55)
        End Get
    End Property

    Public Overrides ReadOnly Property MenuBorder As Color
        Get
            Return Color.FromArgb(84, 90, 104)
        End Get
    End Property

    Public Overrides ReadOnly Property MenuItemBorder As Color
        Get
            Return Color.FromArgb(84, 90, 104)
        End Get
    End Property

    Public Overrides ReadOnly Property MenuItemSelected As Color
        Get
            Return Color.FromArgb(66, 71, 84)
        End Get
    End Property

    Public Overrides ReadOnly Property MenuItemSelectedGradientBegin As Color
        Get
            Return Color.FromArgb(66, 71, 84)
        End Get
    End Property

    Public Overrides ReadOnly Property MenuItemSelectedGradientEnd As Color
        Get
            Return Color.FromArgb(66, 71, 84)
        End Get
    End Property

    Public Overrides ReadOnly Property SeparatorDark As Color
        Get
            Return Color.FromArgb(84, 90, 104)
        End Get
    End Property

    Public Overrides ReadOnly Property SeparatorLight As Color
        Get
            Return Color.FromArgb(44, 47, 55)
        End Get
    End Property
End Class

Friend NotInheritable Class Theme
    Public Shared Dark As Boolean = False
    Private Shared ReadOnly styledTips As New List(Of ToolTip)

    ' "auto" follows the Windows app theme; "dark" and "light" are chosen with the button
    Public Shared Sub Resolve()
        Select Case AppSettings.ThemeMode
            Case "dark"
                Dark = True
            Case "light"
                Dark = False
            Case Else
                Dark = WindowsPrefersDark()
        End Select
    End Sub

    Private Shared Function WindowsPrefersDark() As Boolean
        Try
            Using k As RegistryKey = Registry.CurrentUser.OpenSubKey("Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", False)
                If k Is Nothing Then Return False
                Dim v As Object = k.GetValue("AppsUseLightTheme")
                If v Is Nothing Then Return False
                Return Convert.ToInt32(v) = 0
            End Using
        Catch
            Return False
        End Try
    End Function

    Private Shared Function BackC() As Color
        If Dark Then Return Color.FromArgb(32, 34, 40)
        Return SystemColors.Control
    End Function

    Private Shared Function TextC() As Color
        If Dark Then Return Color.FromArgb(230, 232, 238)
        Return SystemColors.ControlText
    End Function

    Private Shared Function InputBackC() As Color
        If Dark Then Return Color.FromArgb(24, 26, 31)
        Return SystemColors.Window
    End Function

    Private Shared Function InputTextC() As Color
        If Dark Then Return Color.FromArgb(230, 232, 238)
        Return SystemColors.WindowText
    End Function

    Private Shared Function BorderC() As Color
        Return Color.FromArgb(84, 90, 104)
    End Function

    Private Shared Function SplitC() As Color
        If Dark Then Return Color.FromArgb(60, 64, 74)
        Return SystemColors.Control
    End Function

    ' Applies the current theme to a window and everything in it
    Public Shared Sub Apply(ByVal f As Form)
        f.BackColor = BackC()
        f.ForeColor = TextC()
        For Each c As Control In f.Controls
            Style(c)
        Next
        SetTitleBar(f)
    End Sub

    Private Shared Sub Style(ByVal c As Control)
        If TypeOf c Is PictureBox Then
            ' the drawing area keeps its own dark canvas in both themes
        ElseIf TypeOf c Is Button Then
            StyleButton(DirectCast(c, Button))
        ElseIf TypeOf c Is CheckBox Then
            c.BackColor = BackC()
            c.ForeColor = TextC()
        ElseIf TypeOf c Is TextBox Then
            Dim t As TextBox = DirectCast(c, TextBox)
            t.BackColor = InputBackC()
            t.ForeColor = InputTextC()
            If Dark Then
                t.BorderStyle = BorderStyle.FixedSingle
            Else
                t.BorderStyle = BorderStyle.Fixed3D
            End If
            WinTheme(t)
        ElseIf TypeOf c Is ListView Then
            StyleList(DirectCast(c, ListView))
        ElseIf TypeOf c Is ListBox Then
            c.BackColor = InputBackC()
            c.ForeColor = InputTextC()
            WinTheme(c)
        ElseIf TypeOf c Is SplitContainer Then
            c.BackColor = SplitC()
        ElseIf Object.Equals(c.Tag, "banner") Then
            If TypeOf c Is Label Then
                c.BackColor = Color.Transparent
            Else
                c.BackColor = BannerC()
            End If
            c.ForeColor = TextC()
        Else
            c.BackColor = BackC()
            c.ForeColor = TextC()
        End If
        For Each child As Control In c.Controls
            Style(child)
        Next
    End Sub

    Private Shared ReadOnly ownerLists As New List(Of ListView)

    ' Light theme: the normal system list. Dark theme: the program draws it, because the system
    ' draws its grid lines in a fixed light colour and shows the selection too faintly.
    Private Shared Sub StyleList(ByVal lv As ListView)
        lv.BackColor = InputBackC()
        lv.ForeColor = InputTextC()
        WinTheme(lv)
        lv.OwnerDraw = Dark
        lv.GridLines = Not Dark
        If Not ownerLists.Contains(lv) Then
            ownerLists.Add(lv)
            EnableDoubleBuffer(lv)
            AttachListDrawing(lv)
        End If
        lv.Invalidate()
    End Sub

    Private Shared Sub EnableDoubleBuffer(ByVal c As Control)
        Try
            Dim pi As System.Reflection.PropertyInfo = GetType(Control).GetProperty("DoubleBuffered", System.Reflection.BindingFlags.NonPublic Or System.Reflection.BindingFlags.Instance)
            If pi IsNot Nothing Then pi.SetValue(c, True, Nothing)
        Catch
        End Try
    End Sub

    Private Shared Sub AttachListDrawing(ByVal lv As ListView)
        Dim flags As TextFormatFlags = TextFormatFlags.VerticalCenter Or TextFormatFlags.Left Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix

        AddHandler lv.DrawColumnHeader, Sub(s As Object, e As DrawListViewColumnHeaderEventArgs)
                                            If Not Dark Then
                                                e.DrawDefault = True
                                                Return
                                            End If
                                            Using bg As New SolidBrush(Color.FromArgb(44, 47, 55))
                                                e.Graphics.FillRectangle(bg, e.Bounds)
                                            End Using
                                            Using ln As New Pen(Color.FromArgb(70, 75, 88))
                                                e.Graphics.DrawLine(ln, e.Bounds.Right - 1, e.Bounds.Top, e.Bounds.Right - 1, e.Bounds.Bottom - 1)
                                                e.Graphics.DrawLine(ln, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right - 1, e.Bounds.Bottom - 1)
                                            End Using
                                            TextRenderer.DrawText(e.Graphics, e.Header.Text, lv.Font, New Rectangle(e.Bounds.X + 6, e.Bounds.Y, Math.Max(1, e.Bounds.Width - 8), e.Bounds.Height), Color.FromArgb(230, 232, 238), flags)
                                        End Sub

        AddHandler lv.DrawItem, Sub(s As Object, e As DrawListViewItemEventArgs)
                                    If Not Dark Then e.DrawDefault = True
                                End Sub

        AddHandler lv.DrawSubItem, Sub(s As Object, e As DrawListViewSubItemEventArgs)
                                       If Not Dark Then
                                           e.DrawDefault = True
                                           Return
                                       End If
                                       Dim rc As Rectangle = e.Bounds
                                       If e.ColumnIndex = 0 Then rc = New Rectangle(rc.X, rc.Y, lv.Columns(0).Width, rc.Height)
                                       Dim back As Color = Color.FromArgb(24, 26, 31)
                                       Dim fore As Color = Color.FromArgb(230, 232, 238)
                                       If e.Item.Selected Then
                                           If lv.Focused Then
                                               back = Color.FromArgb(46, 94, 158)
                                           Else
                                               back = Color.FromArgb(62, 72, 98)
                                           End If
                                           fore = Color.White
                                       End If
                                       Using bg As New SolidBrush(back)
                                           e.Graphics.FillRectangle(bg, rc)
                                       End Using
                                       Using ln As New Pen(Color.FromArgb(52, 56, 66))
                                           e.Graphics.DrawLine(ln, rc.Right - 1, rc.Top, rc.Right - 1, rc.Bottom - 1)
                                           e.Graphics.DrawLine(ln, rc.Left, rc.Bottom - 1, rc.Right - 1, rc.Bottom - 1)
                                       End Using
                                       TextRenderer.DrawText(e.Graphics, e.SubItem.Text, lv.Font, New Rectangle(rc.X + 6, rc.Y, Math.Max(1, rc.Width - 8), rc.Height), fore, flags)
                                   End Sub

        ' the selected row changes colour with the focus
        AddHandler lv.GotFocus, Sub(s As Object, e As EventArgs) lv.Invalidate()
        AddHandler lv.LostFocus, Sub(s As Object, e As EventArgs) lv.Invalidate()
    End Sub

    Private Shared Function BannerC() As Color
        If Dark Then Return Color.FromArgb(38, 58, 92)
        Return Color.FromArgb(222, 236, 252)
    End Function

    ' Menus that pop up (right-click on the list) in the current theme
    Public Shared Sub StyleMenu(ByVal m As ContextMenuStrip)
        If Dark Then
            m.Renderer = New ToolStripProfessionalRenderer(New DarkColors())
            m.BackColor = Color.FromArgb(44, 47, 55)
            m.ForeColor = Color.FromArgb(230, 232, 238)
        Else
            m.Renderer = New ToolStripProfessionalRenderer()
            m.BackColor = SystemColors.Control
            m.ForeColor = SystemColors.ControlText
        End If
        For Each it As ToolStripItem In m.Items
            it.ForeColor = m.ForeColor
        Next
    End Sub

    Private Shared Sub StyleButton(ByVal b As Button)
        If Object.Equals(b.Tag, "primary") Then
            ' the main action keeps the same blue in both themes
            b.FlatStyle = FlatStyle.Flat
            b.FlatAppearance.BorderSize = 0
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(28, 140, 228)
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(0, 96, 176)
            b.BackColor = Color.FromArgb(0, 120, 212)
            b.ForeColor = Color.White
            Return
        End If
        If Dark Then
            b.FlatStyle = FlatStyle.Flat
            b.FlatAppearance.BorderSize = 1
            b.FlatAppearance.BorderColor = BorderC()
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(66, 71, 84)
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(78, 84, 100)
            b.BackColor = Color.FromArgb(52, 56, 66)
            b.ForeColor = TextC()
        Else
            b.FlatStyle = FlatStyle.Standard
            b.UseVisualStyleBackColor = True
            b.BackColor = SystemColors.Control
            b.ForeColor = SystemColors.ControlText
        End If
    End Sub

    ' Dark (or default) look of scroll bars and column headers
    Private Shared Sub WinTheme(ByVal c As Control)
        Dim go As Action = Sub()
                               Try
                                   If Dark Then
                                       Native.SetWindowTheme(c.Handle, "DarkMode_Explorer", Nothing)
                                   Else
                                       Native.SetWindowTheme(c.Handle, Nothing, Nothing)
                                   End If
                               Catch
                               End Try
                           End Sub
        If c.IsHandleCreated Then
            go()
        Else
            AddHandler c.HandleCreated, Sub(s As Object, e As EventArgs) go()
        End If
    End Sub

    Private Shared Sub SetTitleBar(ByVal f As Form)
        Dim go As Action = Sub()
                               Try
                                   Dim v As Integer = 0
                                   If Dark Then v = 1
                                   If Native.DwmSetWindowAttribute(f.Handle, 20, v, 4) <> 0 Then Native.DwmSetWindowAttribute(f.Handle, 19, v, 4)
                               Catch
                               End Try
                           End Sub
        If f.IsHandleCreated Then
            go()
        Else
            AddHandler f.HandleCreated, Sub(s As Object, e As EventArgs) go()
        End If
    End Sub

    ' Tool tips are drawn by hand in the dark theme
    Public Shared Sub StyleToolTip(ByVal tt As ToolTip)
        tt.OwnerDraw = Dark
        If styledTips.Contains(tt) Then Return
        styledTips.Add(tt)
        AddHandler tt.Popup, Sub(s As Object, e As PopupEventArgs)
                                 If Not Dark OrElse e.AssociatedControl Is Nothing Then Return
                                 Dim sz As Size = TextRenderer.MeasureText(tt.GetToolTip(e.AssociatedControl), SystemFonts.StatusFont)
                                 e.ToolTipSize = New Size(sz.Width + 14, sz.Height + 10)
                             End Sub
        AddHandler tt.Draw, Sub(s As Object, e As DrawToolTipEventArgs)
                                Using bg As New SolidBrush(Color.FromArgb(52, 56, 66))
                                    e.Graphics.FillRectangle(bg, e.Bounds)
                                End Using
                                Using pen As New Pen(BorderC())
                                    e.Graphics.DrawRectangle(pen, 0, 0, e.Bounds.Width - 1, e.Bounds.Height - 1)
                                End Using
                                TextRenderer.DrawText(e.Graphics, e.ToolTipText, SystemFonts.StatusFont, New Point(7, 5), Color.FromArgb(230, 232, 238))
                            End Sub
    End Sub
End Class

Friend NotInheritable Class ErrorLog
    Public Shared ReadOnly LogPath As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory.TrimEnd("\"c), "DesktopIconPositions.log")

    Private Shared Sub Append(ByVal text As String)
        Try
            ' keep the file small: start over when it grows beyond 512 KB
            If File.Exists(LogPath) AndAlso New FileInfo(LogPath).Length > 512 * 1024 Then File.Delete(LogPath)
            File.AppendAllText(LogPath, text, New UTF8Encoding(False))
        Catch
            ' portable mode: if the folder is read-only nothing is written
        End Try
    End Sub

    Public Shared Sub Write(ByVal context As String, ByVal ex As Exception)
        Dim sb As New StringBuilder()
        sb.AppendLine("[" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "] " & context)
        sb.AppendLine("  Version " & AppInfo.Version & " | Windows " & Environment.OSVersion.Version.ToString() & " | 64-bit process: " & Environment.Is64BitProcess.ToString())
        If ex IsNot Nothing Then sb.AppendLine(ex.ToString())
        sb.AppendLine()
        Append(sb.ToString())
    End Sub

    Public Shared Sub Note(ByVal text As String)
        Append("[" & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "] " & text & vbCrLf & vbCrLf)
    End Sub
End Class

' The program is "system DPI aware". If the display scale is changed without signing out, the normal
' screen APIs then report virtualized values. The measurement therefore runs in a temporary
' per-monitor-aware context, which gives the real pixel size and the real scale of the primary screen.
Friend NotInheritable Class ScreenInfo
    Public Shared Sub Read(ByRef pixelsW As Integer, ByRef pixelsH As Integer, ByRef dpi As Integer)
        Dim b As Rectangle = Screen.PrimaryScreen.Bounds
        pixelsW = b.Width
        pixelsH = b.Height
        dpi = 96
        Try
            Using g As Graphics = Graphics.FromHwnd(IntPtr.Zero)
                dpi = CInt(Math.Round(g.DpiX))
            End Using
        Catch
        End Try
        Dim prev As IntPtr = IntPtr.Zero
        Try
            prev = Native.SetThreadDpiAwarenessContext(New IntPtr(-4))    ' PER_MONITOR_AWARE_V2
            If prev <> IntPtr.Zero Then
                Dim w As Integer = Native.GetSystemMetrics(0)               ' SM_CXSCREEN
                Dim h As Integer = Native.GetSystemMetrics(1)               ' SM_CYSCREEN
                If w > 0 AndAlso h > 0 Then
                    pixelsW = w
                    pixelsH = h
                End If
                Dim mon As IntPtr = Native.MonitorFromWindow(IntPtr.Zero, 1UI)   ' MONITOR_DEFAULTTOPRIMARY
                Dim dx As UInteger = 0UI
                Dim dy As UInteger = 0UI
                If mon <> IntPtr.Zero AndAlso Native.GetDpiForMonitor(mon, 0, dx, dy) = 0 AndAlso dx > 0UI Then dpi = CInt(dx)
            End If
        Catch
            ' older Windows: the normal values are kept
        Finally
            If prev <> IntPtr.Zero Then
                Try
                    Native.SetThreadDpiAwarenessContext(prev)
                Catch
                End Try
            End If
        End Try
    End Sub

    Public Shared Function DpiNow() As Integer
        Dim w As Integer = 0
        Dim h As Integer = 0
        Dim d As Integer = 96
        Read(w, h, d)
        Return d
    End Function

    ' Work area (screen without the taskbar) of the primary screen, in real pixels
    Public Shared Function WorkAreaNow() As Rectangle
        Dim wa As Rectangle = Screen.PrimaryScreen.WorkingArea
        Dim prev As IntPtr = IntPtr.Zero
        Try
            prev = Native.SetThreadDpiAwarenessContext(New IntPtr(-4))
            If prev <> IntPtr.Zero Then
                Dim rc As RECTI
                If Native.SystemParametersInfo(48, 0, rc, 0) <> 0 Then      ' SPI_GETWORKAREA
                    wa = New Rectangle(rc.x0, rc.y0, rc.x1 - rc.x0, rc.y1 - rc.y0)
                End If
            End If
        Catch
        Finally
            If prev <> IntPtr.Zero Then
                Try
                    Native.SetThreadDpiAwarenessContext(prev)
                Catch
                End Try
            End If
        End Try
        Return wa
    End Function

    Public Shared Function Percent(ByVal dpi As Integer) As Integer
        Return CInt(Math.Round(dpi * 100.0 / 96.0))
    End Function

    ' "2560x1440 @ 125%"
    Public Shared Function ResText(ByVal res As String, ByVal dpi As Integer) As String
        Return res & " @ " & Percent(dpi).ToString() & "%"
    End Function
End Class

Friend NotInheritable Class AppInfo
    Public Const Version As String = "1.0"

    ' The icon embedded in the .exe (used for the window and the taskbar)
    Public Shared Function WindowIcon() As Icon
        Try
            Return Icon.ExtractAssociatedIcon(Application.ExecutablePath)
        Catch
            Return Nothing
        End Try
    End Function
End Class

Friend NotInheritable Class Store
    Public Shared ReadOnly BaseDir As String = AppDomain.CurrentDomain.BaseDirectory.TrimEnd("\"c)
    Public Shared ReadOnly BackupDir As String = Path.Combine(BaseDir, "Backups")
    Public Shared ReadOnly CachePath As String = Path.Combine(BackupDir, "icons.cache")
    Public Shared ReadOnly SettingsPath As String = Path.Combine(BaseDir, "settings.json")
    Public Shared LastSavedCount As Integer = 0
    Public Const FormatVersion As Integer = 1

    Public Shared Function ScreenText() As String
        Dim w As Integer = 0
        Dim h As Integer = 0
        Dim d As Integer = 96
        ScreenInfo.Read(w, h, d)
        Return w.ToString() & "x" & h.ToString()
    End Function

    Public Shared Function DpiNow() As Integer
        Return ScreenInfo.DpiNow()
    End Function

    Public Shared Function ListBackups(ByVal pattern As String) As List(Of FileInfo)
        Dim r As New List(Of FileInfo)
        If Directory.Exists(BackupDir) Then
            r.AddRange(New DirectoryInfo(BackupDir).GetFiles(pattern))
            r.Sort(Function(a, b) b.LastWriteTime.CompareTo(a.LastWriteTime))
        End If
        Return r
    End Function

    Public Shared Function ReadBackup(ByVal fp As String) As BackupData
        Dim d As Dictionary(Of String, Object) = Json.ReadObject(fp)
        If d Is Nothing OrElse Json.GetInt(d, "Format") <> FormatVersion Then Throw New Exception(Loc.T("errFormat"))
        Dim wd As Dictionary(Of String, Object) = Nothing
        If d.ContainsKey("Work") Then wd = TryCast(d("Work"), Dictionary(Of String, Object))
        Dim arr As System.Collections.IEnumerable = Nothing
        If d.ContainsKey("Icons") Then arr = TryCast(d("Icons"), System.Collections.IEnumerable)

        Dim b As New BackupData()
        b.FilePath = fp
        b.Res = Json.GetStr(d, "Screen")
        b.Created = Json.GetStr(d, "Created")
        b.Dpi = Json.GetInt(d, "Dpi")
        If String.IsNullOrEmpty(b.Res) OrElse b.Dpi <= 0 OrElse wd Is Nothing OrElse arr Is Nothing Then Throw New Exception(Loc.T("errFormat"))
        b.WorkX = Json.GetInt(wd, "X")
        b.WorkY = Json.GetInt(wd, "Y")
        b.WorkW = Json.GetInt(wd, "W")
        b.WorkH = Json.GetInt(wd, "H")

        For Each o As Object In arr
            Dim e As Dictionary(Of String, Object) = TryCast(o, Dictionary(Of String, Object))
            If e IsNot Nothing Then
                Dim ic As New IconInfo()
                ic.Name = Json.GetStr(e, "Name")
                ic.Path = Json.GetStr(e, "Path")
                ic.X = Json.GetInt(e, "X")
                ic.Y = Json.GetInt(e, "Y")
                If ic.Name IsNot Nothing AndAlso ic.Path IsNot Nothing Then b.Icons.Add(ic)
            End If
        Next

        If d.ContainsKey("Layout") Then
            Dim ld As Dictionary(Of String, Object) = TryCast(d("Layout"), Dictionary(Of String, Object))
            If ld IsNot Nothing Then
                Dim lay As New LayoutInfo()
                lay.CellW = Json.GetInt(ld, "CellW")
                lay.CellH = Json.GetInt(ld, "CellH")
                lay.IconW = Json.GetInt(ld, "IconW")
                lay.IconH = Json.GetInt(ld, "IconH")
                lay.IconDX = Json.GetInt(ld, "IconDX")
                lay.IconDY = Json.GetInt(ld, "IconDY")
                lay.LabelDY = Json.GetInt(ld, "LabelDY")
                If lay.CellW > 0 AndAlso lay.CellH > 0 AndAlso lay.IconW > 0 AndAlso lay.IconH > 0 Then b.Layout = lay
            End If
        End If
        Return b
    End Function

    ' refreshIcons = False reuses the pictures already in icons.cache (used for Pre-restore and automatic backups);
    ' a manual backup refreshes every picture, so fixes to shortcuts and thumbnails are picked up.
    Public Shared Function SaveBackup(ByVal prefix As String, Optional ByVal refreshIcons As Boolean = True, Optional ByVal preloaded As List(Of IconInfo) = Nothing) As String
        Dim icons As List(Of IconInfo) = preloaded
        If icons Is Nothing Then icons = DesktopView.GetIcons()
        If icons.Count = 0 Then Throw New Exception(Loc.T("noIcons"))
        LastSavedCount = icons.Count
        IconPictures.ApplyShellIcons(icons, Not refreshIcons)
        If Not Directory.Exists(BackupDir) Then Directory.CreateDirectory(BackupDir)
        Dim fp As String = Path.Combine(BackupDir, String.Format("{0} {1}.json", prefix, DateTime.Now.ToString("yyyyMMdd_HHmmss")))
        Dim items As New List(Of Object)
        For Each ic As IconInfo In icons
            Dim e As New Dictionary(Of String, Object)
            e("Name") = ic.Name
            If Not String.IsNullOrEmpty(ic.Path) Then e("Path") = PathKeys.Normalize(ic.Path)
            e("X") = ic.X
            e("Y") = ic.Y
            items.Add(e)
        Next
        Dim o As New Dictionary(Of String, Object)
        o("Format") = FormatVersion
        o("Created") = DateTime.Now.ToString("s")
        Dim sw As Integer = 0
        Dim sh As Integer = 0
        Dim sd As Integer = 96
        ScreenInfo.Read(sw, sh, sd)
        o("Screen") = sw.ToString() & "x" & sh.ToString()
        o("Dpi") = sd
        Dim wa As Rectangle = ScreenInfo.WorkAreaNow()
        Dim wk As New Dictionary(Of String, Object)
        wk("X") = wa.X
        wk("Y") = wa.Y
        wk("W") = wa.Width
        wk("H") = wa.Height
        o("Work") = wk
        o("Icons") = items
        Try
            Dim lay As LayoutInfo = DesktopView.GetLayout(icons)
            If lay IsNot Nothing Then
                Dim ld As New Dictionary(Of String, Object)
                ld("CellW") = lay.CellW
                ld("CellH") = lay.CellH
                ld("IconW") = lay.IconW
                ld("IconH") = lay.IconH
                ld("IconDX") = lay.IconDX
                ld("IconDY") = lay.IconDY
                ld("LabelDY") = lay.LabelDY
                o("Layout") = ld
            End If
        Catch
        End Try
        Json.WriteObject(fp, o)
        Try
            IconCache.Update(icons)
        Catch ex As Exception
            ErrorLog.Write("icons.cache could not be updated", ex)
        End Try
        Return fp
    End Function
End Class

Friend NotInheritable Class AppSettings
    Public Shared HasBounds As Boolean = False
    Public Shared SavedBounds As Rectangle
    Public Shared Maximized As Boolean = False
    Public Shared Splitter As Integer = 0
    Public Shared ShowDiff As Boolean = True
    Public Shared ThemeMode As String = "auto"
    Public Shared AdaptPositions As Boolean = True

    Public Shared Sub Load()
        Loc.LoadExternal()
        Dim cul As String = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName.ToLowerInvariant()
        If Loc.Has(cul) Then
            Loc.Lang = cul
        Else
            Loc.Lang = "en"
        End If
        Try
            If Not File.Exists(Store.SettingsPath) Then Return
            Dim d As Dictionary(Of String, Object) = Json.ReadObject(Store.SettingsPath)
            If d Is Nothing Then Return
            Dim l As String = Json.GetStr(d, "Lang")
            If Loc.Has(l) Then Loc.Lang = l
            If d.ContainsKey("ShowDiff") AndAlso d("ShowDiff") IsNot Nothing Then ShowDiff = Convert.ToBoolean(d("ShowDiff"))
            If d.ContainsKey("Maximized") AndAlso d("Maximized") IsNot Nothing Then Maximized = Convert.ToBoolean(d("Maximized"))
            Dim w As Integer = Json.GetInt(d, "Width")
            Dim h As Integer = Json.GetInt(d, "Height")
            If w > 0 AndAlso h > 0 Then
                SavedBounds = New Rectangle(Json.GetInt(d, "Left"), Json.GetInt(d, "Top"), w, h)
                HasBounds = True
            End If
            Dim tm As String = Json.GetStr(d, "Theme")
            If tm = "dark" OrElse tm = "light" OrElse tm = "auto" Then ThemeMode = tm
            If d.ContainsKey("Adapt") AndAlso d("Adapt") IsNot Nothing Then AdaptPositions = Convert.ToBoolean(d("Adapt"))
            Splitter = Json.GetInt(d, "Splitter")
        Catch ex As Exception
            ErrorLog.Write("settings.json could not be read", ex)
        End Try
    End Sub
End Class

' =====================================================================
'  Icon image cache (icons.cache: name -> PNG, shared by all backups)
' =====================================================================
Friend NotInheritable Class IconCache
    Private Shared b64 As Dictionary(Of String, String) = Nothing
    Private Shared imgs As New Dictionary(Of String, Image)(StringComparer.OrdinalIgnoreCase)
    Private Shared stamp As DateTime = DateTime.MinValue

    Public Shared Sub Load()
        Dim t As DateTime = DateTime.MinValue
        If File.Exists(Store.CachePath) Then t = File.GetLastWriteTimeUtc(Store.CachePath)
        If b64 IsNot Nothing AndAlso t = stamp Then Return
        stamp = t
        b64 = New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        For Each im As Image In imgs.Values
            If im IsNot Nothing Then im.Dispose()
        Next
        imgs.Clear()
        If t <> DateTime.MinValue Then
            Try
                Dim d As Dictionary(Of String, Object) = Json.ReadObject(Store.CachePath)
                If d IsNot Nothing Then
                    For Each kv As KeyValuePair(Of String, Object) In d
                        b64(kv.Key) = Convert.ToString(kv.Value)
                    Next
                End If
            Catch ex As Exception
                ErrorLog.Write("icons.cache could not be read", ex)
            End Try
        End If
    End Sub

    Public Shared Function Has(ByVal key As String) As Boolean
        If b64 Is Nothing Then Load()
        Return b64.ContainsKey(key)
    End Function

    Public Shared Function GetImage(ByVal name As String) As Image
        If b64 Is Nothing Then Load()
        Dim img As Image = Nothing
        If imgs.TryGetValue(name, img) Then Return img
        Dim s As String = Nothing
        If b64.TryGetValue(name, s) Then
            Try
                Dim bytes As Byte() = Convert.FromBase64String(s)
                Using ms As New MemoryStream(bytes)
                    Using src As Image = Image.FromStream(ms)
                        img = New Bitmap(src)
                    End Using
                End Using
            Catch
                img = Nothing
            End Try
        End If
        imgs(name) = img
        Return img
    End Function

    Public Shared Sub Update(ByVal icons As List(Of IconInfo))
        Load()
        Dim changed As Boolean = False
        For Each ic As IconInfo In icons
            If Not String.IsNullOrEmpty(ic.Png) Then
                Dim cur As String = Nothing
                If Not b64.TryGetValue(ic.Key, cur) OrElse cur <> ic.Png Then
                    b64(ic.Key) = ic.Png
                    Dim old As Image = Nothing
                    If imgs.TryGetValue(ic.Key, old) Then
                        imgs.Remove(ic.Key)
                        If old IsNot Nothing Then old.Dispose()
                    End If
                    changed = True
                End If
            End If
        Next
        If changed Then
            Json.WriteObject(Store.CachePath, b64)
            stamp = File.GetLastWriteTimeUtc(Store.CachePath)
        End If
    End Sub
End Class

' =====================================================================
'  Desktop access through the desktop's own IFolderView (no memory of Explorer is touched)
' =====================================================================
Friend NotInheritable Class DesktopView
    Private Shared failLogged As Boolean = False

    Private Shared Function OpenView() As Object
        Try
            Return OpenViewCore()
        Catch ex As Exception
            If Not failLogged Then
                failLogged = True
                ErrorLog.Write("The desktop view could not be opened", ex)
            End If
            Throw New Exception(Loc.T("errDesktop"), ex)
        End Try
    End Function

    ' Desktop window -> IShellBrowser -> active IShellView (which is also the IFolderView)
    Private Shared Function OpenViewCore() As Object
        Dim shell As Object = CreateObject("Shell.Application")
        Dim wins As Object = shell.Windows()
        Dim loc As Object = 0                 ' CSIDL_DESKTOP
        Dim empty As Object = Nothing
        Dim hwnd As Integer = 0
        Dim disp As Object = wins.FindWindowSW(loc, empty, 8, hwnd, 1)   ' SWC_DESKTOP, SWFO_NEEDDISPATCH
        If disp Is Nothing Then Throw New Exception("The desktop window was not found.")
        Dim sp As IServiceProviderCom = DirectCast(disp, IServiceProviderCom)
        Dim sid As New Guid("4C96BE40-915C-11CF-99D3-00AA004AE837")     ' SID_STopLevelBrowser
        Dim iid As New Guid("000214E2-0000-0000-C000-000000000046")     ' IID_IShellBrowser
        Dim sbObj As Object = Nothing
        If sp.QueryService(sid, iid, sbObj) <> 0 OrElse sbObj Is Nothing Then Throw New Exception("The desktop browser was not found.")
        Dim sb As IShellBrowserCom = DirectCast(sbObj, IShellBrowserCom)
        Dim svObj As Object = Nothing
        If sb.QueryActiveShellView(svObj) <> 0 OrElse svObj Is Nothing Then Throw New Exception("The desktop view was not found.")
        Return svObj
    End Function

    Private Shared Function PidlName(ByVal pidl As IntPtr, ByVal sigdn As Integer) As String
        Dim p As IntPtr = IntPtr.Zero
        If Native.SHGetNameFromIDList(pidl, sigdn, p) <> 0 OrElse p = IntPtr.Zero Then Return Nothing
        Try
            Return Marshal.PtrToStringUni(p)
        Finally
            Native.CoTaskMemFree(p)
        End Try
    End Function

    ' keepPidls = True keeps the item identifiers (needed for moving); the caller must free them
    Private Shared Function Enumerate(ByVal fv As IFolderViewCom, ByVal keepPidls As Boolean) As List(Of IconInfo)
        Dim count As Integer = 0
        If fv.ItemCount(2UI, count) <> 0 Then Throw New Exception("The number of desktop items could not be read.")   ' SVGIO_ALLVIEW
        Dim result As New List(Of IconInfo)
        For i As Integer = 0 To count - 1
            Dim pidl As IntPtr = IntPtr.Zero
            If fv.Item(i, pidl) = 0 AndAlso pidl <> IntPtr.Zero Then
                Dim keep As Boolean = False
                Try
                    Dim pt As POINTI
                    If fv.GetItemPosition(pidl, pt) = 0 Then
                        Dim ic As New IconInfo()
                        ic.Name = PidlName(pidl, 0)                 ' SIGDN_NORMALDISPLAY: the text under the icon
                        ic.Path = PidlName(pidl, &H80028000)        ' SIGDN_DESKTOPABSOLUTEPARSING: the real path / ::{CLSID}
                        If ic.Name Is Nothing Then ic.Name = If(ic.Path, "?")
                        If ic.Path Is Nothing Then ic.Path = ic.Name
                        ic.X = pt.x
                        ic.Y = pt.y
                        If keepPidls Then
                            ic.Pidl = pidl
                            keep = True
                        End If
                        result.Add(ic)
                    End If
                Finally
                    If Not keep Then Native.CoTaskMemFree(pidl)
                End Try
            End If
        Next
        Return result
    End Function

    Public Shared Function GetIcons() As List(Of IconInfo)
        Dim fv As IFolderViewCom = DirectCast(OpenView(), IFolderViewCom)
        Return Enumerate(fv, False)
    End Function

    Public Shared Function AutoArrangeOn() As Boolean
        Dim fv As IFolderViewCom = DirectCast(OpenView(), IFolderViewCom)
        Return fv.GetAutoArrange() = 0       ' S_OK = on, S_FALSE = off
    End Function

    ' Moves every icon that exists both in the backup and on the desktop; returns how many were moved
    Public Shared Function SetIcons(ByVal saved As List(Of IconInfo)) As Integer
        Dim fv As IFolderViewCom = DirectCast(OpenView(), IFolderViewCom)
        Dim cur As List(Of IconInfo) = Enumerate(fv, True)
        Try
            Dim idx As New CurIndex()
            idx.Build(cur)
            Dim pidls As New List(Of IntPtr)
            Dim pts As New List(Of POINTI)
            For Each s As IconInfo In saved
                Dim c As IconInfo = idx.Find(s)
                If c IsNot Nothing Then
                    Dim p As POINTI
                    p.x = s.X
                    p.y = s.Y
                    pidls.Add(c.Pidl)
                    pts.Add(p)
                End If
            Next
            If pidls.Count = 0 Then Return 0
            Dim hr As Integer = fv.SelectAndPositionItems(CUInt(pidls.Count), pidls.ToArray(), pts.ToArray(), &H80UI)   ' SVSI_POSITIONITEM
            If hr <> 0 Then Throw New Exception("SelectAndPositionItems failed (0x" & hr.ToString("X8") & ").")
            Return pidls.Count
        Finally
            For Each ci As IconInfo In cur
                If ci.Pidl <> IntPtr.Zero Then Native.CoTaskMemFree(ci.Pidl)
            Next
        End Try
    End Function

    Private Shared Function DpiScale() As Double
        Return ScreenInfo.DpiNow() / 96.0
    End Function

    ' Smallest distance between two different positions (a column or row of the grid); the fallback when unknown
    Private Shared Function PitchOf(ByVal vals As IEnumerable(Of Integer), ByVal fallback As Integer) As Integer
        Dim v As List(Of Integer) = vals.Distinct().OrderBy(Function(x) x).ToList()
        Dim best As Integer = Integer.MaxValue
        For i As Integer = 1 To v.Count - 1
            Dim d As Integer = v(i) - v(i - 1)
            If d >= 40 AndAlso d < best Then best = d
        Next
        If best = Integer.MaxValue Then Return fallback
        If fallback > 0 Then Return Math.Min(best, fallback)
        Return best
    End Function

    ' Geometry of the desktop grid, for the preview: icon size from IFolderView2, grid pitch from the
    ' icon positions, and typical Explorer margins for the rest. Returns Nothing when it cannot be worked out.
    Public Shared Function GetLayout(ByVal icons As List(Of IconInfo)) As LayoutInfo
        Dim fv2 As IFolderView2Com = DirectCast(OpenView(), IFolderView2Com)
        Dim mode As Integer = 0
        Dim sizeRaw As Integer = 0
        If fv2.GetViewModeAndIconSize(mode, sizeRaw) <> 0 OrElse sizeRaw <= 0 Then Return Nothing
        Dim sp As POINTI
        Dim spX As Integer = 0
        Dim spY As Integer = 0
        If fv2.GetSpacing(sp) = 0 Then
            spX = sp.x
            spY = sp.y
        End If
        Dim dpi As Double = DpiScale()
        Dim cx As Integer = PitchOf(icons.Select(Function(i) i.X), spX)
        Dim cy As Integer = PitchOf(icons.Select(Function(i) i.Y), spY)
        If cx <= 0 OrElse cy <= 0 Then Return Nothing
        ' the size may be given in logical units (48) or already in pixels (60): pick the one that fits the grid
        Dim sz As Integer = CInt(Math.Round(sizeRaw * dpi))
        If sz > cx * 0.8 Then sz = sizeRaw
        Dim lay As New LayoutInfo()
        lay.CellW = cx
        lay.CellH = cy
        lay.IconW = sz
        lay.IconH = sz
        lay.IconDX = (cx - sz) \ 2
        lay.IconDY = CInt(Math.Round(8 * dpi))
        lay.LabelDY = lay.IconDY + sz + CInt(Math.Round(4 * dpi))
        Return lay
    End Function
End Class

' =====================================================================
'  Pictures of the icons (kept in icons.cache): system icon, shortcut arrow, thumbnail
' =====================================================================
Friend NotInheritable Class IconPictures
    Private Shared Function IconBitmap(ByVal himl As IntPtr, ByVal idx As Integer, ByVal flags As Integer) As Bitmap
        Dim h As IntPtr = Native.ImageList_GetIcon(himl, idx, flags)
        If h = IntPtr.Zero Then Return Nothing
        Dim res As Bitmap = Nothing
        Try
            Using ico As Icon = Icon.FromHandle(h)
                res = ico.ToBitmap()
            End Using
        Catch
            res = Nothing
        Finally
            Native.DestroyIcon(h)
        End Try
        Return res
    End Function

    Private Shared Function PixelsOf(ByVal b As Bitmap) As Integer()
        Dim w As Integer = b.Width
        Dim h As Integer = b.Height
        Dim px(w * h - 1) As Integer
        Dim bd As BitmapData = b.LockBits(New Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb)
        Try
            For y As Integer = 0 To h - 1
                Marshal.Copy(New IntPtr(bd.Scan0.ToInt64() + CLng(bd.Stride) * y), px, y * w, w)
            Next
        Finally
            b.UnlockBits(bd)
        End Try
        Return px
    End Function

    ' Pixels that differ between the icon with and without its overlay (the shortcut arrow etc.)
    Private Shared Function ArrowLayer(ByVal b0 As Bitmap, ByVal b1 As Bitmap) As Bitmap
        If b0.Width <> b1.Width OrElse b0.Height <> b1.Height Then Return Nothing
        Dim w As Integer = b0.Width
        Dim h As Integer = b0.Height
        Dim p0 As Integer() = PixelsOf(b0)
        Dim p1 As Integer() = PixelsOf(b1)
        Dim po(w * h - 1) As Integer
        For i As Integer = 0 To po.Length - 1
            If p0(i) <> p1(i) Then po(i) = p1(i)
        Next
        Dim layer As New Bitmap(w, h, PixelFormat.Format32bppArgb)
        Dim bd As BitmapData = layer.LockBits(New Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb)
        Try
            For y As Integer = 0 To h - 1
                Marshal.Copy(po, y * w, New IntPtr(bd.Scan0.ToInt64() + CLng(bd.Stride) * y), w)
            Next
        Finally
            layer.UnlockBits(bd)
        End Try
        Return layer
    End Function

    Private Shared Function Compose(ByVal thumb As Bitmap, ByVal arrow As Bitmap, ByVal side As Integer) As Bitmap
        Dim res As New Bitmap(side, side, PixelFormat.Format32bppArgb)
        Using g As Graphics = Graphics.FromImage(res)
            g.InterpolationMode = InterpolationMode.HighQualityBicubic
            Dim f As Double = Math.Min(side / thumb.Width, side / thumb.Height)
            Dim tw As Integer = Math.Max(1, CInt(thumb.Width * f))
            Dim th As Integer = Math.Max(1, CInt(thumb.Height * f))
            g.DrawImage(thumb, (side - tw) \ 2, (side - th) \ 2, tw, th)
            If arrow IsNot Nothing Then g.DrawImage(arrow, 0, 0, side, side)
        End Using
        Return res
    End Function

    ' Converts a 32-bit HBITMAP from the shell (with alpha) to a managed bitmap
    Private Shared Function HBitmapToBitmap(ByVal hbm As IntPtr) As Bitmap
        Dim src As Bitmap = Bitmap.FromHbitmap(hbm)
        Try
            If Image.GetPixelFormatSize(src.PixelFormat) < 32 Then Return New Bitmap(src)
            Dim w As Integer = src.Width
            Dim h As Integer = src.Height
            Dim rect As New Rectangle(0, 0, w, h)
            Dim buf(w * h * 4 - 1) As Byte
            Dim bd As BitmapData = src.LockBits(rect, ImageLockMode.ReadOnly, src.PixelFormat)
            Try
                Dim row(w * 4 - 1) As Byte
                For y As Integer = 0 To h - 1
                    Marshal.Copy(New IntPtr(bd.Scan0.ToInt64() + CLng(bd.Stride) * y), row, 0, w * 4)
                    Buffer.BlockCopy(row, 0, buf, y * w * 4, w * 4)
                Next
            Finally
                src.UnlockBits(bd)
            End Try
            Dim anyAlpha As Boolean = False
            For i As Integer = 3 To buf.Length - 1 Step 4
                If buf(i) <> 0 Then
                    anyAlpha = True
                    Exit For
                End If
            Next
            If Not anyAlpha Then
                For i As Integer = 3 To buf.Length - 1 Step 4
                    buf(i) = 255
                Next
            End If
            Dim res As New Bitmap(w, h, PixelFormat.Format32bppArgb)
            Dim rd As BitmapData = res.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb)
            Try
                For y As Integer = 0 To h - 1
                    Marshal.Copy(buf, y * w * 4, New IntPtr(rd.Scan0.ToInt64() + CLng(rd.Stride) * y), w * 4)
                Next
            Finally
                res.UnlockBits(rd)
            End Try
            Return res
        Finally
            src.Dispose()
        End Try
    End Function

    ' Names of icons for which no exact picture could be obtained (shown in the log after a backup)
    Public Shared LastNotes As New List(Of String)

    Private Shared genericIdx As Integer = -2

    ' System icon index of the blank "unknown file type" document
    Private Shared Function GenericIndex() As Integer
        If genericIdx <> -2 Then Return genericIdx
        genericIdx = -1
        Try
            Dim fi As New Native.SHFILEINFO()
            Dim r As IntPtr = Native.SHGetFileInfoPath("x.zzzunknown", &H80UI, fi, CUInt(Marshal.SizeOf(GetType(Native.SHFILEINFO))), &H10UI Or &H4000UI)
            If r <> IntPtr.Zero Then genericIdx = fi.iIcon And &HFFFFFF
        Catch
        End Try
        Return genericIdx
    End Function

    ' Asks the shell for the thumbnail of an item (flags = 8, thumbnail only).
    ' Returns Nothing when the item has no thumbnail, e.g. an ordinary icon.
    Private Shared Function ShellImage(ByVal target As String, ByVal px As Integer, ByVal flags As Integer) As Bitmap
        Dim ppv As IntPtr = IntPtr.Zero
        Dim iid As New Guid("BCC18B79-BA16-442F-80C4-8A59C30C463B")
        If Native.SHCreateItemFromParsingName(target, IntPtr.Zero, iid, ppv) <> 0 OrElse ppv = IntPtr.Zero Then Return Nothing
        Dim fac As IShellItemImageFactory = Nothing
        Try
            fac = DirectCast(Marshal.GetObjectForIUnknown(ppv), IShellItemImageFactory)
            Dim sz As New SIZEI()
            sz.cx = px
            sz.cy = px
            Dim hbm As IntPtr = IntPtr.Zero
            If fac.GetImage(sz, flags, hbm) <> 0 OrElse hbm = IntPtr.Zero Then Return Nothing
            Try
                Return HBitmapToBitmap(hbm)
            Finally
                Native.DeleteObject(hbm)
            End Try
        Catch
            Return Nothing
        Finally
            Marshal.Release(ppv)
            If fac IsNot Nothing Then Marshal.ReleaseComObject(fac)
        End Try
    End Function

    Private Shared Function BuildPng(ByVal himl As IntPtr, ByVal idx As Integer, ByVal ov As Integer, ByVal target As String, ByRef note As String) As String
        note = Nothing
        Dim baseBmp As Bitmap = IconBitmap(himl, idx, 0)
        Dim withBmp As Bitmap = Nothing
        If ov > 0 Then withBmp = IconBitmap(himl, idx, (ov << 8) Or 1)
        Dim thumb As Bitmap = Nothing
        Dim outBmp As Bitmap = Nothing
        Dim arrow As Bitmap = Nothing
        Try
            thumb = ShellImage(target, 96, 8)
            ' The blank "unknown file" document usually means a shortcut whose target is missing: report it in the log
            If thumb Is Nothing AndAlso idx = GenericIndex() Then note = "blank icon"
            If thumb IsNot Nothing Then
                If baseBmp IsNot Nothing AndAlso withBmp IsNot Nothing Then arrow = ArrowLayer(baseBmp, withBmp)
                outBmp = Compose(thumb, arrow, 96)
            ElseIf withBmp IsNot Nothing Then
                outBmp = withBmp
            Else
                outBmp = baseBmp
            End If
            If outBmp Is Nothing Then
                note = "no image"
                Return Nothing
            End If
            Using ms As New MemoryStream()
                outBmp.Save(ms, ImageFormat.Png)
                Return Convert.ToBase64String(ms.ToArray())
            End Using
        Finally
            If arrow IsNot Nothing Then arrow.Dispose()
            If thumb IsNot Nothing Then thumb.Dispose()
            If withBmp IsNot Nothing Then withBmp.Dispose()
            If baseBmp IsNot Nothing Then baseBmp.Dispose()
            If outBmp IsNot Nothing Then outBmp.Dispose()
        End Try
    End Function

    ' Replaces the icon images with what the shell shows for each desktop item
    ' (display name -> path -> system icon, shortcut overlay and thumbnail).
    ' With onlyMissing, icons that are already in icons.cache are left alone (fast path for automatic backups).
    Public Shared Sub ApplyShellIcons(ByVal icons As List(Of IconInfo), ByVal onlyMissing As Boolean)
        LastNotes = New List(Of String)
        Dim todo As New List(Of IconInfo)
        For Each ic As IconInfo In icons
            If Not onlyMissing OrElse Not IconCache.Has(ic.Key) Then todo.Add(ic)
        Next
        If todo.Count = 0 Then Return

        Dim himl As IntPtr = IntPtr.Zero
        Try
            Dim iid As New Guid("46EB5926-582E-4017-9FDF-E8998DAA0950")
            If Native.SHGetImageList(2, iid, himl) <> 0 Then Return
            For Each ic As IconInfo In todo
                Dim target As String = ic.Path
                If String.IsNullOrEmpty(target) Then
                    LastNotes.Add(ic.Name & " (no path)")
                Else
                    Try
                        Dim pidl As IntPtr = IntPtr.Zero
                        Dim attrs As UInteger = 0UI
                        If Native.SHParseDisplayName(target, IntPtr.Zero, pidl, 0UI, attrs) <> 0 OrElse pidl = IntPtr.Zero Then
                            LastNotes.Add(ic.Name & " (path not parsed)")
                        Else
                            Try
                                Dim fi As New Native.SHFILEINFO()
                                ' PIDL | SYSICONINDEX | ICON | OVERLAYINDEX (the overlay index is only returned together with ICON)
                                Dim r As IntPtr = Native.SHGetFileInfo(pidl, 0UI, fi, CUInt(Marshal.SizeOf(GetType(Native.SHFILEINFO))), &H8UI Or &H4000UI Or &H100UI Or &H40UI)
                                If fi.hIcon <> IntPtr.Zero Then Native.DestroyIcon(fi.hIcon)
                                If r = IntPtr.Zero Then
                                    LastNotes.Add(ic.Name & " (no icon index)")
                                Else
                                    Dim idx As Integer = fi.iIcon And &HFFFFFF
                                    Dim ov As Integer = (fi.iIcon >> 24) And &HFF
                                    Dim note As String = Nothing
                                    Dim png As String = BuildPng(himl, idx, ov, target, note)
                                    If png IsNot Nothing Then ic.Png = png
                                    If note IsNot Nothing Then LastNotes.Add(ic.Name & " (" & note & ")")
                                End If
                            Finally
                                Native.CoTaskMemFree(pidl)
                            End Try
                        End If
                    Catch ex As Exception
                        LastNotes.Add(ic.Name & " (error)")
                        ErrorLog.Write("Icon picture failed for " & ic.Name, ex)
                    End Try
                End If
            Next
        Catch ex As Exception
            ErrorLog.Write("Icon pictures could not be read", ex)
        Finally
            If himl <> IntPtr.Zero Then
                Try
                    Marshal.Release(himl)
                Catch
                End Try
            End If
        End Try
    End Sub

End Class

' =====================================================================
'  Comparison between a backup and the current desktop
' =====================================================================
Friend NotInheritable Class Diff
    Public Shared Function CurrentMap() As CurIndex
        Try
            Dim icons As List(Of IconInfo) = DesktopView.GetIcons()
            If icons.Count = 0 Then Return Nothing
            Dim m As New CurIndex()
            m.Build(icons)
            Return m
        Catch
            Return Nothing
        End Try
    End Function

    ' 0 = same, 1 = moved, 2 = not on the desktop now
    Public Shared Function StateOf(ByVal ic As IconInfo, ByVal cur As CurIndex) As Integer
        Dim c As IconInfo = cur.Find(ic)
        If c Is Nothing Then Return 2
        If c.X <> ic.X OrElse c.Y <> ic.Y Then Return 1
        Return 0
    End Function

    Public Shared Function Compute(ByVal data As BackupData, ByVal cur As CurIndex) As DiffStats
        Dim s As New DiffStats()
        For Each ic As IconInfo In data.Icons
            Select Case StateOf(ic, cur)
                Case 1
                    s.Moved += 1
                Case 2
                    s.Missing += 1
                Case Else
                    s.Same += 1
            End Select
        Next
        Return s
    End Function
End Class

' =====================================================================
'  Adapting a backup to a different resolution or scale
' =====================================================================
' Icons sit on a grid. When the screen or the scale differs, an icon is not put at the same pixel but in
' the cell of the new grid that has the same distance from the nearest edge of the work area, so icons
' that were in the right-hand or bottom part stay there. Two icons never share a cell.
Friend NotInheritable Class Adapter
    Private Class Axis
        Public Origin As Double
        Public Pitch As Double
        Public K0 As Integer
        Public N As Integer

        Public Sub New(ByVal start As Double, ByVal size As Double, ByVal pitchValue As Double, ByVal originValue As Double)
            Pitch = pitchValue
            Origin = originValue
            K0 = CInt(Math.Ceiling((start - originValue) / pitchValue - 0.01))
            Dim kEnd As Integer = CInt(Math.Floor((start + size - originValue) / pitchValue + 0.01))
            N = Math.Max(1, kEnd - K0)
        End Sub

        Public Function IndexOf(ByVal pos As Double) As Integer
            Dim k As Integer = CInt(Math.Round((pos - Origin) / Pitch))
            Return Math.Max(0, Math.Min(N - 1, k - K0))
        End Function

        Public Function PosOf(ByVal idx As Integer) As Integer
            Return CInt(Math.Round(Origin + (K0 + idx) * Pitch))
        End Function
    End Class

    ' smallest distance between two different positions, or the fallback when there is only one column/row
    Private Shared Function PitchFrom(ByVal vals As IEnumerable(Of Integer), ByVal fallback As Double) As Double
        Dim v As List(Of Integer) = vals.Distinct().OrderBy(Function(x) x).ToList()
        Dim best As Double = Double.MaxValue
        For i As Integer = 1 To v.Count - 1
            Dim d As Integer = v(i) - v(i - 1)
            If d >= 40 AndAlso d < best Then best = d
        Next
        If best = Double.MaxValue Then Return fallback
        Return best
    End Function

    ' the most common remainder of the positions divided by the pitch: where the grid starts
    Private Shared Function OriginOf(ByVal vals As IEnumerable(Of Integer), ByVal pitch As Double) As Double
        Dim p As Integer = Math.Max(1, CInt(Math.Round(pitch)))
        Dim counts As New Dictionary(Of Integer, Integer)
        Dim best As Integer = 0
        Dim bestN As Integer = 0
        For Each x As Integer In vals
            Dim r As Integer = ((x Mod p) + p) Mod p
            Dim n As Integer = 0
            counts.TryGetValue(r, n)
            n += 1
            counts(r) = n
            If n > bestN OrElse (n = bestN AndAlso r < best) Then
                bestN = n
                best = r
            End If
        Next
        Return best
    End Function

    Private Shared Function Remap(ByVal idx As Integer, ByVal nOld As Integer, ByVal nNew As Integer) As Integer
        Dim r As Integer
        If idx * 2 > nOld - 1 Then
            r = nNew - 1 - (nOld - 1 - idx)      ' second half: keep the distance to the far edge
        Else
            r = idx                               ' first half: keep the distance to the near edge
        End If
        Return Math.Max(0, Math.Min(nNew - 1, r))
    End Function

    Private Shared Function CellKey(ByVal c As Integer, ByVal r As Integer) As Long
        Return CLng(c) * 100000L + CLng(r)
    End Function

    ' nearest free cell around (col,row), searching outwards
    Private Shared Sub FindFree(ByVal taken As HashSet(Of Long), ByRef col As Integer, ByRef row As Integer, ByVal nCols As Integer, ByVal nRows As Integer)
        For r As Integer = 1 To nCols + nRows
            For dc As Integer = -r To r
                Dim dr As Integer = r - Math.Abs(dc)
                For sgn As Integer = 0 To 1
                    Dim cc As Integer = col + dc
                    Dim rr As Integer = row + dr
                    If sgn = 1 Then rr = row - dr
                    If cc >= 0 AndAlso cc < nCols AndAlso rr >= 0 AndAlso rr < nRows AndAlso Not taken.Contains(CellKey(cc, rr)) Then
                        col = cc
                        row = rr
                        Return
                    End If
                    If dr = 0 Then Exit For
                Next
            Next
        Next
    End Sub

    Public Shared Function NeedsAdapt(ByVal d As BackupData, ByVal nowRes As String, ByVal nowDpi As Integer) As Boolean
        If d.Res <> nowRes Then Return True
        If d.Dpi <> nowDpi Then Return True
        Return False
    End Function

    ' Returns the backup unchanged when it is not needed, or a copy with adjusted positions
    Public Shared Function MaybeAdapt(ByVal d As BackupData) As BackupData
        If d Is Nothing OrElse Not AppSettings.AdaptPositions OrElse d.Icons.Count = 0 Then Return d
        Dim w As Integer = 0
        Dim h As Integer = 0
        Dim dpi As Integer = 96
        ScreenInfo.Read(w, h, dpi)
        If Not NeedsAdapt(d, w.ToString() & "x" & h.ToString(), dpi) Then Return d
        Try
            Dim cur As List(Of IconInfo) = DesktopView.GetIcons()
            If cur.Count = 0 Then Return d
            Dim lay As LayoutInfo = Nothing
            Try
                lay = DesktopView.GetLayout(cur)
            Catch
            End Try
            Return Adapt(d, cur, lay, w, h, dpi, ScreenInfo.WorkAreaNow())
        Catch ex As Exception
            ErrorLog.Write("Positions could not be adapted", ex)
            Return d
        End Try
    End Function

    Public Shared Function Adapt(ByVal d As BackupData, ByVal cur As List(Of IconInfo), ByVal curLay As LayoutInfo, ByVal nowW As Integer, ByVal nowH As Integer, ByVal nowDpi As Integer, ByVal workNow As Rectangle) As BackupData
        ' work area of the backup
        Dim wxB As Double = d.WorkX
        Dim wyB As Double = d.WorkY
        Dim wwB As Double = d.WorkW
        Dim whB As Double = d.WorkH

        ' grid pitch of the backup (measured from its positions) and of the current desktop
        Dim dpiB As Double = d.Dpi
        Dim pbx As Double = PitchFrom(d.Icons.Select(Function(i) i.X), 75 * dpiB / 96.0)
        Dim pby As Double = PitchFrom(d.Icons.Select(Function(i) i.Y), 80 * dpiB / 96.0)
        Dim f As Double = nowDpi / CDbl(d.Dpi)
        Dim pnx As Double = pbx * f
        Dim pny As Double = pby * f
        If curLay IsNot Nothing Then
            ' trust the measurement of the current desktop when it agrees with what the scale change predicts
            If curLay.CellW > 0 AndAlso Math.Abs(curLay.CellW - pnx) <= 0.25 * pnx Then pnx = curLay.CellW
            If curLay.CellH > 0 AndAlso Math.Abs(curLay.CellH - pny) <= 0.25 * pny Then pny = curLay.CellH
        End If

        Dim obx As Double = OriginOf(d.Icons.Select(Function(i) i.X), pbx)
        Dim oby As Double = OriginOf(d.Icons.Select(Function(i) i.Y), pby)
        Dim onx As Double = 0
        Dim ony As Double = 0
        If cur.Count > 0 Then
            onx = OriginOf(cur.Select(Function(i) i.X), pnx)
            ony = OriginOf(cur.Select(Function(i) i.Y), pny)
        End If

        Dim axBx As New Axis(wxB, wwB, pbx, obx)
        Dim axBy As New Axis(wyB, whB, pby, oby)
        Dim axNx As New Axis(workNow.X, workNow.Width, pnx, onx)
        Dim axNy As New Axis(workNow.Y, workNow.Height, pny, ony)

        Dim n As Integer = d.Icons.Count
        Dim cols(n - 1) As Integer
        Dim rows(n - 1) As Integer
        For k As Integer = 0 To n - 1
            cols(k) = Remap(axBx.IndexOf(d.Icons(k).X), axBx.N, axNx.N)
            rows(k) = Remap(axBy.IndexOf(d.Icons(k).Y), axBy.N, axNy.N)
        Next

        ' no two icons in one cell: the first (top to bottom, left to right) keeps its cell
        Dim order As List(Of Integer) = Enumerable.Range(0, n).OrderBy(Function(k) rows(k)).ThenBy(Function(k) cols(k)).ToList()
        Dim taken As New HashSet(Of Long)
        For Each k As Integer In order
            Dim c As Integer = cols(k)
            Dim r As Integer = rows(k)
            If taken.Contains(CellKey(c, r)) Then FindFree(taken, c, r, axNx.N, axNy.N)
            taken.Add(CellKey(c, r))
            cols(k) = c
            rows(k) = r
        Next

        Dim res As New BackupData()
        res.FilePath = d.FilePath
        res.Created = d.Created
        res.Res = nowW.ToString() & "x" & nowH.ToString()
        res.Dpi = nowDpi
        res.WorkX = workNow.X
        res.WorkY = workNow.Y
        res.WorkW = workNow.Width
        res.WorkH = workNow.Height
        res.Layout = curLay
        res.Adapted = True
        res.AdaptedFrom = ScreenInfo.ResText(d.Res, d.Dpi)
        For k As Integer = 0 To n - 1
            Dim src As IconInfo = d.Icons(k)
            Dim a As New IconInfo()
            a.Name = src.Name
            a.Path = src.Path
            a.X = axNx.PosOf(cols(k))
            a.Y = axNy.PosOf(rows(k))
            res.Icons.Add(a)
        Next
        Return res
    End Function
End Class

' =====================================================================
'  Automatic backup (started at logon with /auto, no window)
' =====================================================================
Friend NotInheritable Class AutoBackup
    Private Const KeepCount As Integer = 20

    Private Shared Function Signature(ByVal icons As List(Of IconInfo)) As String
        Dim parts As New List(Of String)
        For Each ic As IconInfo In icons
            parts.Add(ic.Key & "|" & ic.X.ToString() & "|" & ic.Y.ToString())
        Next
        parts.Sort(StringComparer.Ordinal)
        Return String.Join(";", parts.ToArray())
    End Function

    Public Shared Sub Run()
        ' Wait until the desktop has loaded and the icon count is stable (up to ~90 s)
        Dim prev As Integer = -1
        Dim cur As Integer = 0
        For n As Integer = 0 To 29
            Try
                cur = DesktopView.GetIcons().Count
            Catch
                cur = 0
            End Try
            If cur > 0 AndAlso cur = prev Then Exit For
            prev = cur
            System.Threading.Thread.Sleep(3000)
        Next
        If cur <= 0 Then Return

        ' Skip if nothing changed since the latest automatic backup
        Dim nowIcons As List(Of IconInfo) = DesktopView.GetIcons()
        Dim autos As List(Of FileInfo) = Store.ListBackups("Auto *.json")
        If autos.Count > 0 Then
            Try
                Dim lastData As BackupData = Store.ReadBackup(autos(0).FullName)
                If Signature(lastData.Icons) = Signature(nowIcons) Then Return
            Catch ex As Exception
                ErrorLog.Write("The previous automatic backup could not be compared", ex)
            End Try
        End If

        Store.SaveBackup("Auto", False, nowIcons)

        ' Keep only the newest automatic backups
        Dim oldAutos As List(Of FileInfo) = Store.ListBackups("Auto *.json")
        For k As Integer = KeepCount To oldAutos.Count - 1
            Try
                oldAutos(k).Delete()
            Catch
            End Try
        Next
    End Sub
End Class

' =====================================================================
'  Preview drawing
' =====================================================================
Friend Class HitRect
    Public X As Single
    Public Y As Single
    Public W As Single
    Public H As Single
    Public Tip As String
End Class

Friend Class PreviewState
    Public Data As BackupData
    Public Title As String = ""
    Public Cur As CurIndex
    Public Stats As DiffStats
    Public CurLayout As LayoutInfo
    Public CurDpi As Integer = 0
    Public NoBackups As Boolean = False      ' there are no backups at all
    Public ShowDiff As Boolean = True
End Class

Friend NotInheritable Class PreviewRenderer
    Private Shared dpiScale As Double = 0

    Private Shared Function Dpi() As Double
        If dpiScale = 0 Then
            Using g As Graphics = Graphics.FromHwnd(IntPtr.Zero)
                dpiScale = g.DpiX / 96.0
            End Using
        End If
        Return dpiScale
    End Function

    Private Shared Function ScaleLayout(ByVal l As LayoutInfo, ByVal f As Double) As LayoutInfo
        Dim r As New LayoutInfo()
        r.CellW = CInt(Math.Round(l.CellW * f))
        r.CellH = CInt(Math.Round(l.CellH * f))
        r.IconW = CInt(Math.Round(l.IconW * f))
        r.IconH = CInt(Math.Round(l.IconH * f))
        r.IconDX = CInt(Math.Round(l.IconDX * f))
        r.IconDY = CInt(Math.Round(l.IconDY * f))
        r.LabelDY = CInt(Math.Round(l.LabelDY * f))
        Return r
    End Function

    Private Shared Function PitchOr(ByVal vals As IEnumerable(Of Integer), ByVal fallback As Double) As Double
        Dim v As List(Of Integer) = vals.Distinct().OrderBy(Function(x) x).ToList()
        Dim best As Double = Double.MaxValue
        For i As Integer = 1 To v.Count - 1
            Dim d As Integer = v(i) - v(i - 1)
            If d >= 40 AndAlso d < best Then best = d
        Next
        If best = Double.MaxValue Then Return fallback
        If fallback > 0 Then Return Math.Min(best, fallback)
        Return best
    End Function

    Private Shared Function CellSize(ByVal vals As IEnumerable(Of Integer), ByVal def As Double) As Double
        Dim v As List(Of Integer) = vals.Distinct().OrderBy(Function(x) x).ToList()
        Dim best As Double = Double.MaxValue
        For i As Integer = 1 To v.Count - 1
            Dim d As Integer = v(i) - v(i - 1)
            If d >= def * 0.7 AndAlso d < best Then best = d
        Next
        If best = Double.MaxValue Then Return def
        Return Math.Min(best, def * 1.8)
    End Function

    Public Shared Function Render(ByVal st As PreviewState, ByVal w As Integer, ByVal h As Integer, ByVal rects As List(Of HitRect)) As Bitmap
        Dim bmp As New Bitmap(w, h)
        Try
            Using g As Graphics = Graphics.FromImage(bmp)
                g.SmoothingMode = SmoothingMode.AntiAlias
                g.InterpolationMode = InterpolationMode.HighQualityBicubic
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit
                g.Clear(Color.FromArgb(28, 31, 38))
                If st.Data Is Nothing Then
                    DrawHint(g, w, h, st.NoBackups)
                Else
                    DrawDesktop(g, st, w, h, rects)
                End If
            End Using
        Catch
            bmp.Dispose()
            Throw
        End Try
        Return bmp
    End Function

    Private Shared Sub DrawHint(ByVal g As Graphics, ByVal w As Integer, ByVal h As Integer, ByVal noBackups As Boolean)
        Using f As New Font("Segoe UI", 10.0F)
            Using b As New SolidBrush(Color.FromArgb(150, 155, 165))
                Using sf As New StringFormat()
                    sf.Alignment = StringAlignment.Center
                    sf.LineAlignment = StringAlignment.Center
                    g.DrawString(Loc.T(If(noBackups, "previewEmpty", "previewHint")), f, b, New RectangleF(10.0F, 0.0F, CSng(w - 20), CSng(h)), sf)
                End Using
            End Using
        End Using
    End Sub

    Private Shared Sub DrawDesktop(ByVal g As Graphics, ByVal st As PreviewState, ByVal w As Integer, ByVal h As Integer, ByVal rects As List(Of HitRect))
        Dim icons As List(Of IconInfo) = st.Data.Icons
        Dim sw As Integer = 1920
        Dim sh As Integer = 1080
        Dim mt As System.Text.RegularExpressions.Match = System.Text.RegularExpressions.Regex.Match(st.Data.Res, "^(\d+)x(\d+)$")
        If mt.Success Then
            sw = CInt(mt.Groups(1).Value)
            sh = CInt(mt.Groups(2).Value)
        End If

        Dim dp As Double = Dpi()
        dp = st.Data.Dpi / 96.0       ' the scale the backup was made at
        ' Exact desktop geometry: from the backup, else from the current desktop, else estimated
        Dim lay As LayoutInfo = st.Data.Layout
        If lay Is Nothing Then
            lay = st.CurLayout
            ' geometry of the current desktop, brought to the scale of the backup
            If lay IsNot Nothing AndAlso st.CurDpi > 0 AndAlso st.Data.Dpi <> st.CurDpi Then lay = ScaleLayout(lay, st.Data.Dpi / CDbl(st.CurDpi))
        End If
        Dim cw As Double
        Dim ch As Double
        Dim icW As Double
        Dim icH As Double
        Dim icDX As Double
        Dim icDY As Double
        Dim lblDY As Double
        If lay IsNot Nothing Then
            cw = lay.CellW
            ch = lay.CellH
            icW = lay.IconW
            icH = lay.IconH
            icDX = lay.IconDX
            icDY = lay.IconDY
            lblDY = lay.LabelDY
        Else
            cw = CellSize(icons.Select(Function(i) i.X), 75 * dp)
            ch = CellSize(icons.Select(Function(i) i.Y), 80 * dp)
            Dim isz As Double = Math.Min(cw * 0.64, ch * 0.6)
            icW = isz
            icH = isz
            icDX = (cw - isz) / 2
            icDY = 2
            lblDY = isz + 3
        End If

        ' Explorer's reported spacing can be larger than the real grid: measure the pitch from the positions
        cw = Math.Max(PitchOr(icons.Select(Function(i) i.X), cw), icW * 1.3)
        ch = Math.Max(PitchOr(icons.Select(Function(i) i.Y), ch), icH * 1.3)

        Dim minX As Double = 0
        Dim minY As Double = 0
        Dim maxX As Double = sw
        Dim maxY As Double = sh
        For Each ic As IconInfo In icons
            If ic.X < minX Then minX = ic.X
            If ic.Y < minY Then minY = ic.Y
            If ic.X + cw > maxX Then maxX = ic.X + cw
            If ic.Y + ch > maxY Then maxY = ic.Y + ch
        Next

        Dim pad As Double = 10
        Dim scale As Double = Math.Min((w - 2 * pad) / (maxX - minX), (h - 2 * pad) / (maxY - minY))
        Dim ox As Double = (w - (maxX - minX) * scale) / 2 - minX * scale
        Dim oy As Double = (h - (maxY - minY) * scale) / 2 - minY * scale

        ' Primary screen
        Using scrBrush As New SolidBrush(Color.FromArgb(46, 52, 66))
            Using scrPen As New Pen(Color.FromArgb(95, 105, 130))
                g.FillRectangle(scrBrush, CSng(ox), CSng(oy), CSng(sw * scale), CSng(sh * scale))
                g.DrawRectangle(scrPen, CSng(ox), CSng(oy), CSng(sw * scale), CSng(sh * scale))
            End Using
        End Using

        Dim cwS As Double = cw * scale
        Dim chS As Double = ch * scale
        Dim iwS As Double = icW * scale
        Dim ihS As Double = icH * scale
        Dim idxS As Double = icDX * scale
        Dim idyS As Double = icDY * scale
        Dim ldyS As Double = lblDY * scale
        Dim sideS As Double = Math.Min(iwS, ihS)
        Dim fontPx As Double = 12 * dp * scale
        Dim showLabels As Boolean = (fontPx >= 8)

        Dim diffOn As Boolean = (st.ShowDiff AndAlso st.Cur IsNot Nothing)

        Dim font As Font = Nothing
        If showLabels Then font = New Font("Segoe UI", CSng(fontPx), FontStyle.Regular, GraphicsUnit.Pixel)
        Dim txtBrush As New SolidBrush(Color.FromArgb(235, 238, 245))
        Dim fbBrush As New SolidBrush(Color.FromArgb(110, 150, 230))
        Dim sf As New StringFormat()
        sf.Alignment = StringAlignment.Center
        sf.Trimming = StringTrimming.EllipsisCharacter
        sf.FormatFlags = StringFormatFlags.LineLimit

        Dim greenPen As New Pen(Color.FromArgb(80, 205, 125), 2.0F)
        Dim ghostPen As New Pen(Color.FromArgb(235, 165, 60), 1.5F)
        ghostPen.DashStyle = DashStyle.Dash
        Dim redPen As New Pen(Color.FromArgb(235, 90, 90), 1.5F)
        redPen.DashStyle = DashStyle.Dash
        Dim arrowPen As New Pen(Color.FromArgb(190, 235, 165, 60), 1.5F)
        arrowPen.CustomEndCap = New AdjustableArrowCap(4.0F, 4.0F)

        ' Pass 1: states, plus current positions (ghosts) and arrows underneath
        Dim states(icons.Count - 1) As Integer
        For k As Integer = 0 To icons.Count - 1
            Dim ic As IconInfo = icons(k)
            Dim state As Integer = 0
            If diffOn Then
                state = Diff.StateOf(ic, st.Cur)
                If state = 1 Then
                    Dim cn As IconInfo = st.Cur.Find(ic)
                    Dim gx As Double = ox + cn.X * scale + idxS
                    Dim gy As Double = oy + cn.Y * scale + idyS
                    Dim tx As Double = ox + ic.X * scale + idxS
                    Dim ty As Double = oy + ic.Y * scale + idyS
                    g.DrawRectangle(ghostPen, CSng(gx), CSng(gy), CSng(iwS), CSng(ihS))
                    g.DrawLine(arrowPen, CSng(gx + iwS / 2), CSng(gy + ihS / 2), CSng(tx + iwS / 2), CSng(ty + ihS / 2))
                End If
            End If
            states(k) = state
        Next

        ' Pass 2: the icons at their backed-up positions
        For k As Integer = 0 To icons.Count - 1
            Dim ic As IconInfo = icons(k)
            Dim px As Double = ox + ic.X * scale
            Dim py As Double = oy + ic.Y * scale
            Dim ix As Double = px + idxS
            Dim iy As Double = py + idyS
            Dim imx As Double = ix + (iwS - sideS) / 2
            Dim imy As Double = iy + (ihS - sideS) / 2
            Dim img As Image = IconCache.GetImage(ic.Key)
            If img IsNot Nothing Then
                Dim fitF As Double = Math.Min(sideS / img.Width, sideS / img.Height)
                Dim dw As Double = img.Width * fitF
                Dim dh As Double = img.Height * fitF
                g.DrawImage(img, CSng(imx + (sideS - dw) / 2), CSng(imy + (sideS - dh) / 2), CSng(dw), CSng(dh))
            Else
                g.FillRectangle(fbBrush, CSng(imx), CSng(imy), CSng(sideS), CSng(sideS))
            End If
            If states(k) = 1 Then
                g.DrawRectangle(greenPen, CSng(ix - 2), CSng(iy - 2), CSng(iwS + 4), CSng(ihS + 4))
            ElseIf states(k) = 2 Then
                g.DrawRectangle(redPen, CSng(ix - 2), CSng(iy - 2), CSng(iwS + 4), CSng(ihS + 4))
            End If
            If showLabels Then
                ' Explorer shows at most two lines, with "..." when the name is longer
                Dim mgS As Double = 9 * scale
                Dim lineH As Double = font.GetHeight(g)
                Dim lblW As Double = Math.Max(1.0, cwS - 2 * mgS)
                Dim rc As New RectangleF(CSng(ix + iwS / 2 - lblW / 2), CSng(py + ldyS), CSng(lblW), CSng(Math.Min(Math.Max(1.0, chS - ldyS), lineH * 2.05)))
                g.DrawString(ic.Name, font, txtBrush, rc, sf)
            End If
            Dim tip As String = ic.Name
            If states(k) = 1 Then
                tip = Loc.T("tipMoved", ic.Name)
            ElseIf states(k) = 2 Then
                tip = Loc.T("tipMissing", ic.Name)
            End If
            Dim hr As New HitRect()
            hr.X = CSng(ix + iwS / 2 - cwS / 2)
            hr.Y = CSng(py)
            hr.W = CSng(cwS)
            hr.H = CSng(chS)
            hr.Tip = tip
            rects.Add(hr)
        Next

        ' Legend (only when something differs)
        If diffOn AndAlso st.Stats IsNot Nothing AndAlso (st.Stats.Moved + st.Stats.Missing) > 0 Then
            Using lf As New Font("Segoe UI", 11.0F, FontStyle.Regular, GraphicsUnit.Pixel)
                Using bgBrush As New SolidBrush(Color.FromArgb(190, 20, 22, 28))
                    g.FillRectangle(bgBrush, 0.0F, CSng(h - 26), CSng(w), 26.0F)
                End Using
                Dim lx As Single = 10.0F
                Dim ly As Single = CSng(h - 20)
                Dim pens As Pen() = New Pen() {greenPen, ghostPen, redPen}
                Dim texts As String() = New String() {Loc.T("legendMove"), Loc.T("legendFrom"), Loc.T("legendMissing")}
                For k As Integer = 0 To 2
                    g.DrawRectangle(pens(k), lx, ly + 2.0F, 10.0F, 10.0F)
                    Dim tw As Single = g.MeasureString(texts(k), lf).Width
                    g.DrawString(texts(k), lf, txtBrush, lx + 15.0F, ly)
                    lx = lx + 15.0F + tw + 12.0F
                Next
            End Using
        End If

        If font IsNot Nothing Then font.Dispose()
        txtBrush.Dispose()
        fbBrush.Dispose()
        sf.Dispose()
        greenPen.Dispose()
        ghostPen.Dispose()
        redPen.Dispose()
        arrowPen.Dispose()
    End Sub
End Class

Friend NotInheritable Class PreviewUi
    Public Shared Sub SetPic(ByVal pb As PictureBox, ByVal st As PreviewState)
        Dim w As Integer = pb.ClientSize.Width
        Dim h As Integer = pb.ClientSize.Height
        If w < 40 OrElse h < 40 Then Return
        Dim rects As New List(Of HitRect)
        Dim bmp As Bitmap = PreviewRenderer.Render(st, w, h, rects)
        Dim old As Image = pb.Image
        pb.Image = bmp
        pb.Tag = rects
        If old IsNot Nothing Then old.Dispose()
    End Sub

    Public Shared Sub AttachHover(ByVal pb As PictureBox, ByVal tip As ToolTip)
        Dim last As String = ""
        AddHandler pb.MouseMove, Sub(s As Object, e As MouseEventArgs)
                                     Dim name As String = ""
                                     Dim rects As List(Of HitRect) = TryCast(pb.Tag, List(Of HitRect))
                                     If rects IsNot Nothing Then
                                         For k As Integer = rects.Count - 1 To 0 Step -1
                                             Dim r As HitRect = rects(k)
                                             If e.X >= r.X AndAlso e.X <= r.X + r.W AndAlso e.Y >= r.Y AndAlso e.Y <= r.Y + r.H Then
                                                 name = r.Tip
                                                 Exit For
                                             End If
                                         Next
                                     End If
                                     If name <> last Then
                                         last = name
                                         tip.SetToolTip(pb, name)
                                     End If
                                 End Sub
    End Sub
End Class

' =====================================================================
'  Large preview window
' =====================================================================
Friend Class LargePreviewForm
    Inherits Form

    Private ReadOnly pb As New PictureBox()
    Private ReadOnly st As PreviewState
    Private ReadOnly tip As New ToolTip()

    Public Sub New(ByVal state As PreviewState, ByVal title As String)
        st = state
        Me.Text = title
        Me.Size = New Size(1200, 720)
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.Sizable
        Me.MaximizeBox = True
        Me.MinimizeBox = False
        Me.MinimumSize = New Size(400, 300)
        Dim ico1 As Icon = AppInfo.WindowIcon()
        If ico1 IsNot Nothing Then Me.Icon = ico1
        Me.KeyPreview = True
        pb.Dock = DockStyle.Fill
        pb.BackColor = Color.FromArgb(28, 31, 38)
        Me.Controls.Add(pb)
        PreviewUi.AttachHover(pb, tip)
        If Theme.Dark Then Theme.Apply(Me)
        Theme.StyleToolTip(tip)
        AddHandler pb.SizeChanged, Sub(s As Object, e As EventArgs) PreviewUi.SetPic(pb, st)
        AddHandler Me.Shown, Sub(s As Object, e As EventArgs) PreviewUi.SetPic(pb, st)
        AddHandler Me.KeyDown, Sub(s As Object, e As KeyEventArgs)
                                   If e.KeyCode = Keys.Escape Then Me.Close()
                               End Sub
    End Sub

    Protected Overrides Sub OnFormClosed(ByVal e As FormClosedEventArgs)
        If pb.Image IsNot Nothing Then pb.Image.Dispose()
        MyBase.OnFormClosed(e)
    End Sub
End Class

' =====================================================================
'  Language dialog
' =====================================================================
Friend Class LangItem
    Public Code As String
    Public Title As String

    Public Overrides Function ToString() As String
        Return Title
    End Function
End Class

Friend Class SettingsForm
    Inherits Form

    Private ReadOnly lst As New ListBox()
    Private ReadOnly rbAuto As New RadioButton()
    Private ReadOnly rbDark As New RadioButton()
    Private ReadOnly rbLight As New RadioButton()
    Private ReadOnly chkAutoBackup As New CheckBox()
    Private ReadOnly chkAdaptPos As New CheckBox()
    Private ReadOnly btnExport As New Button()
    Private ReadOnly btnFolder As New Button()
    Private ReadOnly btnAbout As New Button()
    Private ReadOnly btnOk As New Button()
    Private ReadOnly btnCancel As New Button()
    Public ResultLang As String
    Public ResultTheme As String
    Public ResultAuto As Boolean
    Public ResultAdapt As Boolean

    Public Sub New(ByVal lang As String, ByVal themeMode As String, ByVal autoOn As Boolean, ByVal adaptOn As Boolean)
        Loc.LoadExternal()
        ResultLang = lang
        ResultTheme = themeMode
        ResultAuto = autoOn
        ResultAdapt = adaptOn

        Me.Text = Loc.T("settingsTitle")
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.ShowInTaskbar = False
        Me.StartPosition = FormStartPosition.CenterParent
        Me.ClientSize = New Size(470, 490)
        Me.Font = New Font("Segoe UI", 9.5F)
        Dim ico As Icon = AppInfo.WindowIcon()
        If ico IsNot Nothing Then Me.Icon = ico

        Dim lblLang As New Label()
        lblLang.Text = Loc.T("langTitle")
        lblLang.Location = New Point(12, 12)
        lblLang.Size = New Size(440, 22)

        lst.Location = New Point(12, 36)
        lst.Size = New Size(446, 130)
        lst.IntegralHeight = False
        For Each code As String In Loc.Codes()
            Dim it As New LangItem()
            it.Code = code
            it.Title = Loc.DisplayName(code)
            lst.Items.Add(it)
            If String.Equals(code, lang, StringComparison.OrdinalIgnoreCase) Then lst.SelectedItem = it
        Next

        btnExport.Text = Loc.T("langExport")
        btnExport.Location = New Point(12, 172)
        btnExport.Size = New Size(260, 32)

        Dim lblTheme As New Label()
        lblTheme.Text = Loc.T("lblTheme")
        lblTheme.Location = New Point(12, 220)
        lblTheme.Size = New Size(440, 22)

        rbAuto.Text = Loc.T("optAuto")
        rbAuto.Location = New Point(12, 246)
        rbAuto.Size = New Size(240, 24)
        rbDark.Text = Loc.T("optDark")
        rbDark.Location = New Point(258, 246)
        rbDark.Size = New Size(90, 24)
        rbLight.Text = Loc.T("optLight")
        rbLight.Location = New Point(354, 246)
        rbLight.Size = New Size(100, 24)
        rbAuto.Checked = (themeMode <> "dark" AndAlso themeMode <> "light")
        rbDark.Checked = (themeMode = "dark")
        rbLight.Checked = (themeMode = "light")

        chkAutoBackup.Text = Loc.T("chkAuto")
        chkAutoBackup.Location = New Point(12, 290)
        chkAutoBackup.Size = New Size(446, 24)
        chkAutoBackup.Checked = autoOn
        chkAdaptPos.Text = Loc.T("chkAdapt")
        chkAdaptPos.Location = New Point(12, 320)
        chkAdaptPos.Size = New Size(446, 24)
        chkAdaptPos.Checked = adaptOn

        btnFolder.Text = Loc.T("btnFolder")
        btnFolder.Location = New Point(12, 366)
        btnFolder.Size = New Size(200, 32)
        btnAbout.Text = Loc.T("btnAbout")
        btnAbout.Location = New Point(220, 366)
        btnAbout.Size = New Size(140, 32)

        btnOk.Text = Loc.T("btnOk")
        btnOk.Location = New Point(280, 440)
        btnOk.Size = New Size(86, 34)
        btnOk.DialogResult = DialogResult.OK
        btnOk.Tag = "primary"
        btnCancel.Text = Loc.T("btnCancel")
        btnCancel.Location = New Point(374, 440)
        btnCancel.Size = New Size(84, 34)
        btnCancel.DialogResult = DialogResult.Cancel
        Me.AcceptButton = btnOk
        Me.CancelButton = btnCancel

        Me.Controls.AddRange(New Control() {lblLang, lst, btnExport, lblTheme, rbAuto, rbDark, rbLight, chkAutoBackup, chkAdaptPos, btnFolder, btnAbout, btnOk, btnCancel})

        AddHandler btnOk.Click, Sub(s As Object, e As EventArgs) Collect()
        AddHandler btnExport.Click, Sub(s As Object, e As EventArgs)
                                        Try
                                            Dim fp As String = Loc.ExportTemplate()
                                            MessageBox.Show(Me, Loc.T("langExported", fp), Loc.T("langTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information)
                                            System.Diagnostics.Process.Start("explorer.exe", "/select,""" & fp & """")
                                        Catch ex As Exception
                                            ErrorLog.Write("The language template could not be saved", ex)
                                            MessageBox.Show(Me, ex.Message, Loc.T("errTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                                        End Try
                                    End Sub
        AddHandler btnFolder.Click, Sub(s As Object, e As EventArgs)
                                        Try
                                            If Not Directory.Exists(Store.BackupDir) Then Directory.CreateDirectory(Store.BackupDir)
                                            System.Diagnostics.Process.Start("explorer.exe", """" & Store.BackupDir & """")
                                        Catch ex As Exception
                                            ErrorLog.Write("The backup folder could not be opened", ex)
                                        End Try
                                    End Sub
        AddHandler btnAbout.Click, Sub(s As Object, e As EventArgs)
                                       MessageBox.Show(Me, Loc.T("aboutText", AppInfo.Version, Store.BaseDir, ErrorLog.LogPath), Loc.T("aboutTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information)
                                   End Sub
        Theme.Apply(Me)
    End Sub

    Private Sub Collect()
        Dim it As LangItem = TryCast(lst.SelectedItem, LangItem)
        If it IsNot Nothing Then ResultLang = it.Code
        If rbDark.Checked Then
            ResultTheme = "dark"
        ElseIf rbLight.Checked Then
            ResultTheme = "light"
        Else
            ResultTheme = "auto"
        End If
        ResultAuto = chkAutoBackup.Checked
        ResultAdapt = chkAdaptPos.Checked
    End Sub
End Class

Friend Class HistoryForm
    Inherits Form

    Public Sub New(ByVal lines As List(Of String))
        Me.Text = Loc.T("historyTitle")
        Me.StartPosition = FormStartPosition.CenterParent
        Me.ClientSize = New Size(760, 420)
        Me.MinimumSize = New Size(400, 240)
        Me.Font = New Font("Segoe UI", 9.5F)
        Me.ShowInTaskbar = False
        Me.KeyPreview = True
        Dim ico As Icon = AppInfo.WindowIcon()
        If ico IsNot Nothing Then Me.Icon = ico
        Dim tb As New TextBox()
        tb.Multiline = True
        tb.ReadOnly = True
        tb.ScrollBars = ScrollBars.Vertical
        tb.Dock = DockStyle.Fill
        tb.Text = String.Join(vbCrLf, lines.ToArray())
        Me.Controls.Add(tb)
        Theme.Apply(Me)
        AddHandler Me.Shown, Sub(s As Object, e As EventArgs)
                                 tb.SelectionStart = tb.TextLength
                                 tb.SelectionLength = 0
                                 tb.ScrollToCaret()
                             End Sub
        AddHandler Me.KeyDown, Sub(s As Object, e As KeyEventArgs)
                                   If e.KeyCode = Keys.Escape Then Me.Close()
                               End Sub
    End Sub
End Class

Friend Class BackupEntry
    Public FilePath As String
    Public Time As DateTime
    Public TypeKey As String
    Public Count As String
    Public ScreenText As String
End Class

' =====================================================================
'  Main window
' =====================================================================
Friend Class MainForm
    Inherits Form

    Private Const RunKeyPath As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const RunName As String = "DesktopIconPositionsAutoBackup"

    Private pnlTop As Panel
    Private lblInfo As Label
    Private btnSettings As Button
    Private btnBackup As Button
    Private btnRestore As Button
    Private btnBrowse As Button
    Private btnZoom As Button
    Private pnlStatus As Panel
    Private lblStatus As Label
    Private lblHistory As Label
    Private split As SplitContainer
    Private txtSearch As TextBox
    Private lvBackups As ListView
    Private lblEmpty As Label
    Private pnlListButtons As Panel
    Private btnFolder As Button
    Private btnDelete As Button
    Private ctxList As ContextMenuStrip
    Private miRestore As ToolStripMenuItem
    Private miDelete As ToolStripMenuItem
    Private miFolder As ToolStripMenuItem
    Private picPreview As PictureBox
    Private pnlCap As Panel
    Private lblCap As Label
    Private chkDiff As CheckBox
    Private pnlConfirm As Panel
    Private lblConfirm As Label
    Private btnYes As Button
    Private btnNo As Button
    Private tip As ToolTip

    Private st As New PreviewState()
    Private lastPrev As DateTime = DateTime.Now
    Private suppress As Boolean = False
    Private redrawTimer As Timer
    Private bannerTimer As Timer
    Private lastRedraw As DateTime = DateTime.MinValue
    Private redrawFailed As Boolean = False
    Private rawBackup As BackupData
    Private cachedPath As String = ""
    Private cachedStamp As DateTime = DateTime.MinValue
    Private shownPath As String = ""
    Private ReadOnly metaCache As New Dictionary(Of String, String())
    Private ReadOnly entries As New List(Of BackupEntry)
    Private ReadOnly history As New List(Of String)
    Private fitting As Boolean = False

    ' restore flow: 0 = nothing shown, 1 = asking, 2 = done (with Undo)
    Private bannerMode As Integer = 0
    Private pendingData As BackupData
    Private undoPath As String

    Public Sub New()
        Me.ClientSize = New Size(1200, 640)
        Me.MinimumSize = New Size(1000, 560)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.Font = New Font("Segoe UI", 9.5F)
        Me.KeyPreview = True
        Dim ico As Icon = AppInfo.WindowIcon()
        If ico IsNot Nothing Then Me.Icon = ico

        st.ShowDiff = AppSettings.ShowDiff
        BuildUi()
        WireEvents()
        RestoreWindow()
        Theme.Apply(Me)
        Theme.StyleMenu(ctxList)
        Theme.StyleToolTip(tip)

        ApplyLang(False)
        RefreshList()
        Log(Loc.T("logFolder", Store.BackupDir))
    End Sub

    ' ---------------------------------------------------------------
    Private Function MakeButton(ByVal x As Integer, ByVal y As Integer, ByVal w As Integer, ByVal h As Integer) As Button
        Dim b As New Button()
        b.Location = New Point(x, y)
        b.Size = New Size(w, h)
        Return b
    End Function

    Private Sub BuildUi()
        tip = New ToolTip()

        ' ---- top bar: the main actions ----
        pnlTop = New Panel()
        pnlTop.Dock = DockStyle.Top
        pnlTop.Height = 84
        lblInfo = New Label()
        lblInfo.Location = New Point(15, 10)
        lblInfo.Size = New Size(900, 22)
        lblInfo.AutoEllipsis = True
        btnSettings = MakeButton(0, 5, 150, 28)
        btnBackup = MakeButton(15, 42, 180, 36)
        btnRestore = MakeButton(205, 42, 200, 36)
        btnRestore.Tag = "primary"
        btnBrowse = MakeButton(415, 42, 200, 36)
        btnZoom = MakeButton(625, 42, 200, 36)
        pnlTop.Controls.AddRange(New Control() {lblInfo, btnSettings, btnBackup, btnRestore, btnBrowse, btnZoom})

        ' ---- status bar ----
        pnlStatus = New Panel()
        pnlStatus.Dock = DockStyle.Bottom
        pnlStatus.Height = 28
        lblStatus = New Label()
        lblStatus.Dock = DockStyle.Fill
        lblStatus.TextAlign = ContentAlignment.MiddleLeft
        lblStatus.AutoEllipsis = True
        lblStatus.Padding = New Padding(12, 0, 0, 0)
        lblStatus.Cursor = Cursors.Hand
        lblHistory = New Label()
        lblHistory.Dock = DockStyle.Right
        lblHistory.Width = 120
        lblHistory.TextAlign = ContentAlignment.MiddleRight
        lblHistory.Padding = New Padding(0, 0, 14, 0)
        lblHistory.Cursor = Cursors.Hand
        pnlStatus.Controls.Add(lblStatus)
        pnlStatus.Controls.Add(lblHistory)

        ' ---- splitter: left = backups, right = preview ----
        split = New SplitContainer()
        split.Dock = DockStyle.Fill
        split.SplitterWidth = 7
        split.FixedPanel = FixedPanel.Panel1
        split.Panel1.Padding = New Padding(12, 0, 4, 10)
        split.Panel2.Padding = New Padding(4, 0, 12, 10)

        lvBackups = New ListView()
        lvBackups.Dock = DockStyle.Fill
        lvBackups.View = View.Details
        lvBackups.FullRowSelect = True
        lvBackups.MultiSelect = False
        lvBackups.GridLines = True
        lvBackups.HideSelection = False
        Dim rowHeight As New ImageList()
        rowHeight.ImageSize = New Size(1, 30)
        lvBackups.SmallImageList = rowHeight
        lvBackups.Columns.Add("", 170)
        lvBackups.Columns.Add("", 130)
        lvBackups.Columns.Add("", 70)
        lvBackups.Columns.Add("", 150)

        lblEmpty = New Label()
        lblEmpty.Dock = DockStyle.Fill
        lblEmpty.TextAlign = ContentAlignment.MiddleCenter
        lblEmpty.Padding = New Padding(20)
        lblEmpty.Visible = False

        txtSearch = New TextBox()
        txtSearch.Dock = DockStyle.Top

        pnlListButtons = New Panel()
        pnlListButtons.Dock = DockStyle.Bottom
        pnlListButtons.Height = 46
        btnFolder = MakeButton(0, 10, 150, 30)
        btnDelete = MakeButton(160, 10, 150, 30)
        pnlListButtons.Controls.AddRange(New Control() {btnFolder, btnDelete})

        ctxList = New ContextMenuStrip()
        miRestore = New ToolStripMenuItem()
        miRestore.Font = New Font(ctxList.Font, FontStyle.Bold)
        miDelete = New ToolStripMenuItem()
        miFolder = New ToolStripMenuItem()
        ctxList.Items.Add(miRestore)
        ctxList.Items.Add(miDelete)
        ctxList.Items.Add(New ToolStripSeparator())
        ctxList.Items.Add(miFolder)
        lvBackups.ContextMenuStrip = ctxList

        ' ---- preview ----
        picPreview = New PictureBox()
        picPreview.Dock = DockStyle.Fill
        picPreview.BorderStyle = BorderStyle.FixedSingle
        picPreview.BackColor = Color.FromArgb(28, 31, 38)

        pnlCap = New Panel()
        pnlCap.Dock = DockStyle.Bottom
        pnlCap.Height = 30
        lblCap = New Label()
        lblCap.Dock = DockStyle.Fill
        lblCap.TextAlign = ContentAlignment.MiddleLeft
        lblCap.AutoEllipsis = True
        chkDiff = New CheckBox()
        chkDiff.Dock = DockStyle.Right
        chkDiff.Width = 300
        chkDiff.Checked = st.ShowDiff
        pnlCap.Controls.Add(lblCap)
        pnlCap.Controls.Add(chkDiff)

        ' the question before a restore, and afterwards the result with Undo
        pnlConfirm = New Panel()
        pnlConfirm.Dock = DockStyle.Top
        pnlConfirm.Height = 84
        pnlConfirm.Visible = False
        pnlConfirm.Tag = "banner"
        lblConfirm = New Label()
        lblConfirm.Tag = "banner"
        btnYes = MakeButton(0, 0, 130, 34)
        btnYes.Tag = "primary"
        btnNo = MakeButton(0, 0, 110, 34)
        pnlConfirm.Controls.AddRange(New Control() {lblConfirm, btnYes, btnNo})

        ' Fill controls are added first, edge-docked ones after them
        split.Panel1.Controls.Add(lvBackups)
        split.Panel1.Controls.Add(lblEmpty)
        split.Panel1.Controls.Add(txtSearch)
        split.Panel1.Controls.Add(pnlListButtons)
        split.Panel2.Controls.Add(picPreview)
        split.Panel2.Controls.Add(pnlCap)
        split.Panel2.Controls.Add(pnlConfirm)
        Me.Controls.Add(split)
        Me.Controls.Add(pnlStatus)
        Me.Controls.Add(pnlTop)

        PreviewUi.AttachHover(picPreview, tip)

        redrawTimer = New Timer()
        redrawTimer.Interval = 40
        AddHandler redrawTimer.Tick, Sub(s As Object, e As EventArgs)
                                         redrawTimer.Stop()
                                         DoRedraw()
                                     End Sub
        bannerTimer = New Timer()
        bannerTimer.Interval = 20000
        AddHandler bannerTimer.Tick, Sub(s As Object, e As EventArgs)
                                         bannerTimer.Stop()
                                         If bannerMode = 2 Then HideBanner()
                                     End Sub
    End Sub

    Private Sub WireEvents()
        AddHandler pnlTop.Resize, Sub(s As Object, e As EventArgs) LayoutTop()
        AddHandler pnlConfirm.Resize, Sub(s As Object, e As EventArgs) LayoutConfirm()
        AddHandler btnSettings.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnSettings)
        AddHandler btnBackup.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnBackup)
        AddHandler btnRestore.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnRestore)
        AddHandler btnBrowse.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnBrowse)
        AddHandler btnZoom.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnZoom)
        AddHandler picPreview.DoubleClick, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnZoom)
        AddHandler picPreview.SizeChanged, Sub(s As Object, e As EventArgs) ScheduleRedraw()
        AddHandler lvBackups.SelectedIndexChanged, Sub(s As Object, e As EventArgs) OnSelectionChanged()
        AddHandler lvBackups.DoubleClick, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnRestore)
        AddHandler lvBackups.ClientSizeChanged, Sub(s As Object, e As EventArgs) FitListColumns()
        AddHandler txtSearch.TextChanged, Sub(s As Object, e As EventArgs) RunSafe(AddressOf FillListDefault)
        AddHandler btnFolder.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnFolder)
        AddHandler btnDelete.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnDelete)
        AddHandler miRestore.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnRestore)
        AddHandler miDelete.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnDelete)
        AddHandler miFolder.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnFolder)
        AddHandler ctxList.Opening, Sub(s As Object, e As System.ComponentModel.CancelEventArgs)
                                        e.Cancel = (lvBackups.SelectedItems.Count = 0)
                                    End Sub
        AddHandler chkDiff.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnDiff)
        AddHandler btnYes.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnBannerYes)
        AddHandler btnNo.Click, Sub(s As Object, e As EventArgs) HideBanner()
        AddHandler lblStatus.Click, Sub(s As Object, e As EventArgs) OnHistory()
        AddHandler lblHistory.Click, Sub(s As Object, e As EventArgs) OnHistory()
        AddHandler Me.Shown, Sub(s As Object, e As EventArgs) OnShownInit()
        AddHandler Me.Activated, Sub(s As Object, e As EventArgs) OnActivatedRefresh()
        AddHandler Me.KeyDown, Sub(s As Object, e As KeyEventArgs) OnFormKey(e)
        LayoutTop()
        LayoutConfirm()
    End Sub

    Private Sub LayoutTop()
        btnSettings.Left = pnlTop.ClientSize.Width - btnSettings.Width - 15
        lblInfo.Width = Math.Max(100, btnSettings.Left - 25)
    End Sub

    Private Sub LayoutConfirm()
        Dim w As Integer = pnlConfirm.ClientSize.Width
        Dim h As Integer = pnlConfirm.ClientSize.Height
        btnNo.Top = (h - btnNo.Height) \ 2
        btnYes.Top = btnNo.Top
        btnNo.Left = w - btnNo.Width - 12
        btnYes.Left = btnNo.Left - btnYes.Width - 8
        lblConfirm.Left = 12
        lblConfirm.Top = 6
        lblConfirm.Width = Math.Max(50, btnYes.Left - 24)
        lblConfirm.Height = Math.Max(20, h - 12)
    End Sub

    Private Sub RestoreWindow()
        If AppSettings.HasBounds Then
            Dim vis As Boolean = False
            For Each sc As Screen In Screen.AllScreens
                If sc.WorkingArea.IntersectsWith(AppSettings.SavedBounds) Then vis = True
            Next
            If vis AndAlso AppSettings.SavedBounds.Width >= 1000 AndAlso AppSettings.SavedBounds.Height >= 560 Then
                Me.StartPosition = FormStartPosition.Manual
                Me.Bounds = AppSettings.SavedBounds
            End If
            If AppSettings.Maximized Then Me.WindowState = FormWindowState.Maximized
        End If
    End Sub

    Private Sub OnShownInit()
        Try
            split.Panel1MinSize = 380
            split.Panel2MinSize = 260
        Catch
        End Try
        Dim sd As Integer = 560
        If AppSettings.Splitter > 0 Then sd = AppSettings.Splitter
        Try
            split.SplitterDistance = sd
        Catch
            Try
                split.SplitterDistance = 560
            Catch
            End Try
        End Try
    End Sub

    Private Sub OnActivatedRefresh()
        If lvBackups.SelectedItems.Count > 0 AndAlso (DateTime.Now - lastPrev).TotalSeconds > 2 Then
            RunSafe(AddressOf UpdatePreview)
        End If
    End Sub

    Protected Overrides Sub OnFormClosing(ByVal e As FormClosingEventArgs)
        SaveSettings()
        MyBase.OnFormClosing(e)
    End Sub

    Private Sub SaveSettings()
        Try
            Dim b As Rectangle = Me.Bounds
            If Me.WindowState <> FormWindowState.Normal Then b = Me.RestoreBounds
            Dim o As New Dictionary(Of String, Object)
            o("Lang") = Loc.Lang
            o("Left") = b.Left
            o("Top") = b.Top
            o("Width") = b.Width
            o("Height") = b.Height
            o("Maximized") = (Me.WindowState = FormWindowState.Maximized)
            o("Splitter") = split.SplitterDistance
            o("ShowDiff") = chkDiff.Checked
            o("Theme") = AppSettings.ThemeMode
            o("Adapt") = AppSettings.AdaptPositions
            Json.WriteObject(Store.SettingsPath, o)
        Catch
            ' Portable mode: if the program folder is read-only, settings are simply not saved.
        End Try
    End Sub

    ' ---------------------------------------------------------------
    '  Messages: the last one is shown in the status bar, all of them in the history
    ' ---------------------------------------------------------------
    Private Sub Log(ByVal msg As String)
        history.Add("[" & DateTime.Now.ToString("HH:mm:ss") & "] " & msg)
        If history.Count > 500 Then history.RemoveAt(0)
        lblStatus.Text = msg
    End Sub

    Private Sub RunSafe(ByVal act As Action)
        Try
            act()
        Catch ex As Exception
            ErrorLog.Write("Action failed", ex)
            Log(Loc.T("logError", ex.Message))
            MessageBox.Show(Me, ex.Message & vbLf & vbLf & Loc.T("errLogHint", ErrorLog.LogPath), Loc.T("errTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub OnHistory()
        Using f As New HistoryForm(history)
            f.ShowDialog(Me)
        End Using
    End Sub

    Private Sub SetCue(ByVal tb As TextBox, ByVal text As String)
        Dim go As Action = Sub() Native.SendMessageStr(tb.Handle, &H1501, New IntPtr(1), text)
        If tb.IsHandleCreated Then
            go()
        Else
            AddHandler tb.HandleCreated, Sub(s As Object, e As EventArgs) go()
        End If
    End Sub

    Private Sub ApplyLang(ByVal refreshPreview As Boolean)
        Me.Text = Loc.T("title")
        btnSettings.Text = Loc.T("btnSettings")
        btnBackup.Text = Loc.T("btnBackup")
        btnRestore.Text = Loc.T("btnRestore")
        btnBrowse.Text = Loc.T("btnBrowse")
        btnZoom.Text = Loc.T("btnZoom")
        btnFolder.Text = Loc.T("btnFolder")
        btnDelete.Text = Loc.T("btnDelete")
        chkDiff.Text = Loc.T("chkDiff")
        lblHistory.Text = Loc.T("statusHistory")
        miRestore.Text = Loc.T("btnRestore")
        miDelete.Text = Loc.T("btnDelete")
        miFolder.Text = Loc.T("btnFolder")
        lvBackups.Columns(0).Text = Loc.T("colWhen")
        lvBackups.Columns(1).Text = Loc.T("colType")
        lvBackups.Columns(2).Text = Loc.T("colCount")
        lvBackups.Columns(3).Text = Loc.T("colScreen")
        SetCue(txtSearch, Loc.T("searchHint"))
        FillList(Nothing)
        UpdateInfo()
        If refreshPreview Then
            Try
                UpdatePreview()
            Catch
            End Try
        End If
    End Sub

    Private Sub UpdateInfo()
        Try
            lblInfo.Text = Loc.T("info", DesktopView.GetIcons().Count, Store.ScreenText(), ScreenInfo.Percent(Store.DpiNow()))
        Catch
            lblInfo.Text = Loc.T("infoErr")
        End Try
    End Sub

    ' ---------------------------------------------------------------
    '  The list of backups
    ' ---------------------------------------------------------------
    Private Function CurrentSelectedPath() As String
        If lvBackups.SelectedItems.Count = 0 Then Return Nothing
        Return Convert.ToString(lvBackups.SelectedItems(0).Tag)
    End Function

    Private Shared Function TypeKey(ByVal fileName As String) As String
        If fileName.StartsWith("Auto ", StringComparison.OrdinalIgnoreCase) Then Return "typeAuto"
        If fileName.StartsWith("Pre-restore ", StringComparison.OrdinalIgnoreCase) Then Return "typePre"
        If fileName.StartsWith("Imported ", StringComparison.OrdinalIgnoreCase) Then Return "typeImported"
        Return "typeManual"
    End Function

    Private Shared Function WhenText(ByVal t As DateTime) As String
        If t.Date = DateTime.Today Then Return Loc.T("today", t.ToString("HH:mm"))
        If t.Date = DateTime.Today.AddDays(-1) Then Return Loc.T("yesterday", t.ToString("HH:mm"))
        Return t.ToString("dd/MM/yyyy HH:mm")
    End Function

    ' reads the backup files (the details of each file are remembered until the file changes)
    Private Sub RefreshList(Optional ByVal selectPath As String = Nothing)
        If selectPath Is Nothing Then selectPath = CurrentSelectedPath()
        entries.Clear()
        For Each fi As FileInfo In Store.ListBackups("*.json")
            Dim key As String = fi.FullName & "|" & fi.LastWriteTimeUtc.Ticks.ToString()
            Dim meta As String() = Nothing
            If Not metaCache.TryGetValue(key, meta) Then
                meta = New String() {"?", "?"}
                Try
                    Dim d As BackupData = Store.ReadBackup(fi.FullName)
                    meta(0) = ScreenInfo.ResText(d.Res, d.Dpi)
                    meta(1) = d.Icons.Count.ToString()
                Catch
                End Try
                metaCache(key) = meta
            End If
            Dim en As New BackupEntry()
            en.FilePath = fi.FullName
            en.Time = fi.LastWriteTime
            en.TypeKey = TypeKey(fi.Name)
            en.ScreenText = meta(0)
            en.Count = meta(1)
            entries.Add(en)
        Next
        FillList(selectPath)
    End Sub

    Private Sub FillListDefault()
        FillList(Nothing)
    End Sub

    ' shows the entries that match the search text, or the message for an empty list
    Private Sub FillList(ByVal selectPath As String)
        If selectPath Is Nothing Then selectPath = CurrentSelectedPath()
        Dim filter As String = txtSearch.Text.Trim()
        suppress = True
        lvBackups.BeginUpdate()
        lvBackups.Items.Clear()
        Dim toSelect As ListViewItem = Nothing
        For Each en As BackupEntry In entries
            Dim whenTxt As String = WhenText(en.Time)
            Dim typeTxt As String = Loc.T(en.TypeKey)
            Dim hay As String = whenTxt & " " & typeTxt & " " & en.ScreenText & " " & Path.GetFileName(en.FilePath)
            If filter.Length = 0 OrElse hay.IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) >= 0 Then
                Dim it As New ListViewItem(whenTxt)
                it.SubItems.Add(typeTxt)
                it.SubItems.Add(en.Count)
                it.SubItems.Add(en.ScreenText)
                it.Tag = en.FilePath
                lvBackups.Items.Add(it)
                If toSelect Is Nothing AndAlso selectPath IsNot Nothing AndAlso String.Equals(en.FilePath, selectPath, StringComparison.OrdinalIgnoreCase) Then toSelect = it
            End If
        Next
        lvBackups.EndUpdate()
        suppress = False

        Dim none As Boolean = (lvBackups.Items.Count = 0)
        lvBackups.Visible = Not none
        lblEmpty.Visible = none
        If none Then
            If entries.Count = 0 Then
                lblEmpty.Text = Loc.T("emptyList")
            Else
                lblEmpty.Text = Loc.T("emptyFilter")
            End If
        End If
        st.NoBackups = (entries.Count = 0)

        If none Then
            shownPath = ""
            RunSafe(AddressOf UpdatePreview)
        Else
            If toSelect Is Nothing Then toSelect = lvBackups.Items(0)
            suppress = True
            toSelect.Selected = True
            suppress = False
            toSelect.EnsureVisible()
            ' the preview only needs updating when another backup is now selected
            If Not String.Equals(shownPath, Convert.ToString(toSelect.Tag), StringComparison.OrdinalIgnoreCase) Then RunSafe(AddressOf UpdatePreview)
        End If
    End Sub

    ' The last column takes whatever width is left, so the header has no empty (unstyled) part
    Private Sub FitListColumns()
        If fitting OrElse lvBackups.Columns.Count < 2 Then Return
        fitting = True
        Try
            Dim used As Integer = 0
            For i As Integer = 0 To lvBackups.Columns.Count - 2
                used += lvBackups.Columns(i).Width
            Next
            Dim w As Integer = lvBackups.ClientSize.Width - used
            If w < 70 Then w = 70
            Dim last As ColumnHeader = lvBackups.Columns(lvBackups.Columns.Count - 1)
            If last.Width <> w Then last.Width = w
        Finally
            fitting = False
        End Try
    End Sub

    Private Sub OnSelectionChanged()
        If suppress OrElse lvBackups.SelectedItems.Count = 0 Then Return
        RunSafe(AddressOf UpdatePreview)
    End Sub

    ' ---------------------------------------------------------------
    '  The preview
    ' ---------------------------------------------------------------
    Private Sub UpdatePreview()
        IconCache.Load()
        lastPrev = DateTime.Now
        If lvBackups.SelectedItems.Count = 0 Then
            st.Data = Nothing
            st.Stats = Nothing
            st.Title = ""
            lblCap.Text = ""
            shownPath = ""
        Else
            Dim fp As String = Convert.ToString(lvBackups.SelectedItems(0).Tag)
            Dim stamp As DateTime = File.GetLastWriteTimeUtc(fp)
            Dim d As BackupData = Nothing
            If rawBackup IsNot Nothing AndAlso cachedPath = fp AndAlso cachedStamp = stamp Then
                d = rawBackup
            Else
                Try
                    d = Store.ReadBackup(fp)
                    cachedPath = fp
                    cachedStamp = stamp
                    rawBackup = d
                Catch ex As Exception
                    ErrorLog.Write("Backup could not be read: " & fp, ex)
                End Try
            End If
            shownPath = fp
            If d Is Nothing Then
                st.Data = Nothing
                st.Stats = Nothing
                st.Title = ""
                lblCap.Text = ""
                RedrawPreview()
                Return
            End If
            d = Adapter.MaybeAdapt(d)       ' what will really happen on this screen
            st.Data = d
            st.Title = Path.GetFileName(fp)
            Dim cap As String = Loc.T("previewCap", st.Title, d.Icons.Count, ScreenInfo.ResText(d.Res, d.Dpi))
            If d.Adapted Then cap = cap & "  |  " & Loc.T("capAdapted", d.AdaptedFrom)
            st.Cur = Diff.CurrentMap()
            st.CurDpi = Store.DpiNow()
            st.CurLayout = Nothing
            Try
                st.CurLayout = DesktopView.GetLayout(DesktopView.GetIcons())
            Catch
            End Try
            st.Stats = Nothing
            If st.Cur IsNot Nothing Then
                st.Stats = Diff.Compute(d, st.Cur)
                If st.ShowDiff Then
                    cap = cap & "   |   " & Loc.T("diffSummary", st.Stats.Moved, st.Stats.Same, st.Stats.Missing)
                End If
            End If
            lblCap.Text = cap
        End If
        RedrawPreview()
    End Sub

    Private Sub RedrawPreview()
        PreviewUi.SetPic(picPreview, st)
    End Sub

    ' Redraw at most ~30 times per second while the window or splitter is being dragged,
    ' with a final redraw when the movement stops.
    Private Sub ScheduleRedraw()
        If (DateTime.Now - lastRedraw).TotalMilliseconds >= 30 Then
            redrawTimer.Stop()
            DoRedraw()
        Else
            redrawTimer.Stop()
            redrawTimer.Start()
        End If
    End Sub

    Private Sub DoRedraw()
        lastRedraw = DateTime.Now
        Try
            RedrawPreview()
        Catch ex As Exception
            ' log once; a dialog on every frame would be unusable
            If Not redrawFailed Then
                redrawFailed = True
                ErrorLog.Write("Preview drawing failed", ex)
            End If
        End Try
    End Sub

    Private Sub OnDiff()
        st.ShowDiff = chkDiff.Checked
        UpdatePreview()
    End Sub

    Private Sub OnZoom()
        If st.Data Is Nothing Then Return
        IconCache.Load()
        Using f As New LargePreviewForm(st, st.Title)
            f.ShowDialog(Me)
        End Using
    End Sub

    ' ---------------------------------------------------------------
    '  Save, restore, undo
    ' ---------------------------------------------------------------
    Private Sub OnBackup()
        Dim fp As String = Store.SaveBackup("Icons")
        Log(Loc.T("logSaved", Store.LastSavedCount, Path.GetFileName(fp)))
        If IconPictures.LastNotes.Count > 0 Then
            Log(Loc.T("logIconNotes", String.Join(", ", IconPictures.LastNotes.Take(8).ToArray())))
            ErrorLog.Note("Icons without an exact picture: " & String.Join(", ", IconPictures.LastNotes.ToArray()))
        End If
        RefreshList(fp)
        UpdateInfo()
    End Sub

    Private Sub OnRestore()
        Dim fp As String = CurrentSelectedPath()
        If fp Is Nothing Then
            Log(Loc.T("selectFirst"))
            Return
        End If
        BeginRestore(fp)
    End Sub

    ' a backup file from anywhere: it is copied into the backups folder, then restored like any other
    Private Sub OnBrowse()
        Dim src As String = Nothing
        Using dlg As New OpenFileDialog()
            dlg.Filter = Loc.T("filter")
            If Directory.Exists(Store.BackupDir) Then dlg.InitialDirectory = Store.BackupDir
            If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
            src = dlg.FileName
        End Using
        Store.ReadBackup(src)          ' throws if the file is not a backup of this version
        Dim dest As String = src
        If Not String.Equals(Path.GetDirectoryName(src), Store.BackupDir, StringComparison.OrdinalIgnoreCase) Then
            If Not Directory.Exists(Store.BackupDir) Then Directory.CreateDirectory(Store.BackupDir)
            dest = Path.Combine(Store.BackupDir, "Imported " & DateTime.Now.ToString("yyyyMMdd_HHmmss") & ".json")
            File.Copy(src, dest)
            Log(Loc.T("logImported", Path.GetFileName(src)))
        End If
        RefreshList(dest)
        BeginRestore(dest)
    End Sub

    Private Sub BeginRestore(ByVal fp As String)
        If DesktopView.AutoArrangeOn() Then Throw New Exception(Loc.T("autoArr"))
        Dim d As BackupData = Adapter.MaybeAdapt(Store.ReadBackup(fp))
        Dim lines As New List(Of String)
        lines.Add(Loc.T("bannerRestore", Path.GetFileName(fp)))
        Dim cur As CurIndex = Diff.CurrentMap()
        If cur IsNot Nothing Then
            Dim sts As DiffStats = Diff.Compute(d, cur)
            If sts.Moved = 0 Then
                HideBanner()
                Log(Loc.T("nothingToDo"))
                Return
            End If
            lines.Add(Loc.T("diffSummary", sts.Moved, sts.Same, sts.Missing))
        End If
        If d.Adapted Then
            lines.Add(Loc.T("adaptInfo", d.AdaptedFrom, ScreenInfo.ResText(d.Res, d.Dpi)).Trim())
        Else
            Dim nowRes As String = Store.ScreenText()
            If d.Res <> nowRes Then lines.Add(Loc.T("resWarn", d.Res, nowRes).Trim())
            Dim nowDpi As Integer = Store.DpiNow()
            If d.Dpi <> nowDpi Then lines.Add(Loc.T("dpiWarn", ScreenInfo.Percent(d.Dpi), ScreenInfo.Percent(nowDpi)).Trim())
        End If
        pendingData = d
        ShowBanner(1, String.Join(vbLf, lines.ToArray()))
    End Sub

    Private Sub ShowBanner(ByVal mode As Integer, ByVal text As String)
        bannerTimer.Stop()
        bannerMode = mode
        lblConfirm.Text = text
        If mode = 1 Then
            btnYes.Text = Loc.T("restoreT")
            btnYes.Visible = True
            btnNo.Text = Loc.T("btnCancel")
        Else
            btnYes.Text = Loc.T("btnUndo")
            btnYes.Visible = (undoPath IsNot Nothing)
            btnNo.Text = Loc.T("btnOk")
            bannerTimer.Start()
        End If
        pnlConfirm.Visible = True
        LayoutConfirm()
        If mode = 1 Then btnYes.Focus()
    End Sub

    Private Sub HideBanner()
        bannerTimer.Stop()
        bannerMode = 0
        pendingData = Nothing
        pnlConfirm.Visible = False
    End Sub

    Private Sub OnBannerYes()
        If bannerMode = 1 Then
            ExecuteRestore()
        ElseIf bannerMode = 2 Then
            UndoRestore()
        End If
    End Sub

    Private Sub ExecuteRestore()
        Dim d As BackupData = pendingData
        If d Is Nothing Then Return
        HideBanner()
        undoPath = Store.SaveBackup("Pre-restore", False)
        Dim moved As Integer = DesktopView.SetIcons(d.Icons)
        Dim missing As Integer = d.Icons.Count - moved
        Dim note As String = ""
        If missing > 0 Then note = Loc.T("logMissing", missing)
        Dim msg As String = Loc.T("logRestore", moved, note)
        Log(msg)
        RefreshList()
        UpdatePreview()
        ShowBanner(2, msg)
    End Sub

    Private Sub UndoRestore()
        Dim fp As String = undoPath
        HideBanner()
        If fp Is Nothing OrElse Not File.Exists(fp) Then Return
        Dim b As BackupData = Store.ReadBackup(fp)
        Dim moved As Integer = DesktopView.SetIcons(b.Icons)
        undoPath = Nothing
        Log(Loc.T("logUndo", moved))
        UpdatePreview()
    End Sub

    Private Sub OnFolder()
        If Not Directory.Exists(Store.BackupDir) Then Directory.CreateDirectory(Store.BackupDir)
        System.Diagnostics.Process.Start("explorer.exe", """" & Store.BackupDir & """")
    End Sub

    Private Sub OnDelete()
        Dim fp As String = CurrentSelectedPath()
        If fp Is Nothing Then Return
        If MessageBox.Show(Me, Loc.T("delConfirm", Path.GetFileName(fp)), Loc.T("delTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.Yes Then
            File.Delete(fp)
            Log(Loc.T("logDeleted", Path.GetFileName(fp)))
            RefreshList()
        End If
    End Sub

    ' ---------------------------------------------------------------
    '  Keyboard: Ctrl+S save, Ctrl+F search, Enter restore, Delete delete, Esc closes the question
    ' ---------------------------------------------------------------
    Private Sub OnFormKey(ByVal e As KeyEventArgs)
        If e.Control AndAlso e.KeyCode = Keys.S Then
            e.SuppressKeyPress = True
            RunSafe(AddressOf OnBackup)
        ElseIf e.Control AndAlso e.KeyCode = Keys.F Then
            e.SuppressKeyPress = True
            txtSearch.Focus()
        ElseIf e.KeyCode = Keys.Escape AndAlso pnlConfirm.Visible Then
            HideBanner()
        ElseIf lvBackups.Focused AndAlso e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            RunSafe(AddressOf OnRestore)
        ElseIf lvBackups.Focused AndAlso e.KeyCode = Keys.Delete Then
            RunSafe(AddressOf OnDelete)
        End If
    End Sub

    ' ---------------------------------------------------------------
    '  Settings
    ' ---------------------------------------------------------------
    Private Sub OnSettings()
        Using f As New SettingsForm(Loc.Lang, AppSettings.ThemeMode, AutoEnabled(), AppSettings.AdaptPositions)
            If f.ShowDialog(Me) <> DialogResult.OK Then Return
            If f.ResultAuto <> AutoEnabled() Then SetAuto(f.ResultAuto)
            Dim adaptChanged As Boolean = (f.ResultAdapt <> AppSettings.AdaptPositions)
            AppSettings.AdaptPositions = f.ResultAdapt
            If f.ResultTheme <> AppSettings.ThemeMode Then
                AppSettings.ThemeMode = f.ResultTheme
                Theme.Resolve()
                Theme.Apply(Me)
                Theme.StyleMenu(ctxList)
                Theme.StyleToolTip(tip)
            End If
            Loc.Lang = f.ResultLang
            ApplyLang(True)
            If adaptChanged Then HideBanner()
        End Using
    End Sub

    ' ---------------------------------------------------------------
    '  Auto backup at logon (HKCU Run key; the only thing outside the folder, and only if you tick it)
    ' ---------------------------------------------------------------
    Private Function RunValue() As String
        Return """" & Application.ExecutablePath & """ /auto"
    End Function

    Private Function AutoEnabled() As Boolean
        Try
            Using k As RegistryKey = Registry.CurrentUser.OpenSubKey(RunKeyPath, False)
                If k Is Nothing Then Return False
                Dim v As String = TryCast(k.GetValue(RunName), String)
                Return String.Equals(v, RunValue(), StringComparison.OrdinalIgnoreCase)
            End Using
        Catch
            Return False
        End Try
    End Function

    Private Sub SetAuto(ByVal enable As Boolean)
        Using k As RegistryKey = Registry.CurrentUser.OpenSubKey(RunKeyPath, True)
            If enable Then
                k.SetValue(RunName, RunValue())
                Log(Loc.T("logAutoOn"))
            Else
                k.DeleteValue(RunName, False)
                Log(Loc.T("logAutoOff"))
            End If
        End Using
    End Sub
End Class
