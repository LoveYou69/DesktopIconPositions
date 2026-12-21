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
        Application.Run(New MainForm())
    End Sub
End Module

' =====================================================================
'  Native API
' =====================================================================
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
    Declare Unicode Function FindWindow Lib "user32.dll" Alias "FindWindowW" (ByVal cls As String, ByVal title As String) As IntPtr
    Declare Unicode Function FindWindowEx Lib "user32.dll" Alias "FindWindowExW" (ByVal parent As IntPtr, ByVal after As IntPtr, ByVal cls As String, ByVal title As String) As IntPtr
    Declare Function SendMessage Lib "user32.dll" Alias "SendMessageW" (ByVal h As IntPtr, ByVal msg As Integer, ByVal w As IntPtr, ByVal l As IntPtr) As IntPtr
    Declare Function GetWindowThreadProcessId Lib "user32.dll" (ByVal h As IntPtr, ByRef pid As UInteger) As UInteger
    Declare Function GetWindowLong Lib "user32.dll" Alias "GetWindowLongW" (ByVal h As IntPtr, ByVal idx As Integer) As Integer
    Declare Function SetProcessDPIAware Lib "user32.dll" () As Boolean
    Declare Function DestroyIcon Lib "user32.dll" (ByVal h As IntPtr) As Boolean
    Declare Function OpenProcess Lib "kernel32.dll" (ByVal access As UInteger, ByVal inherit As Boolean, ByVal pid As UInteger) As IntPtr
    Declare Function VirtualAllocEx Lib "kernel32.dll" (ByVal proc As IntPtr, ByVal addr As IntPtr, ByVal size As UIntPtr, ByVal allocType As UInteger, ByVal protect As UInteger) As IntPtr
    Declare Function VirtualFreeEx Lib "kernel32.dll" (ByVal proc As IntPtr, ByVal addr As IntPtr, ByVal size As UIntPtr, ByVal freeType As UInteger) As Boolean
    Declare Function ReadProcessMemory Lib "kernel32.dll" (ByVal proc As IntPtr, ByVal addr As IntPtr, ByVal buf As Byte(), ByVal size As Integer, ByRef bytesRead As IntPtr) As Boolean
    Declare Function WriteProcessMemory Lib "kernel32.dll" (ByVal proc As IntPtr, ByVal addr As IntPtr, ByVal buf As Byte(), ByVal size As Integer, ByRef bytesWritten As IntPtr) As Boolean
    Declare Function CloseHandle Lib "kernel32.dll" (ByVal h As IntPtr) As Boolean
    Declare Function SHGetImageList Lib "shell32.dll" (ByVal which As Integer, ByRef riid As Guid, ByRef ppv As IntPtr) As Integer
    Declare Function ImageList_GetIcon Lib "comctl32.dll" (ByVal himl As IntPtr, ByVal idx As Integer, ByVal flags As Integer) As IntPtr
    Declare Unicode Function SHParseDisplayName Lib "shell32.dll" (ByVal name As String, ByVal bc As IntPtr, ByRef pidl As IntPtr, ByVal attrIn As UInteger, ByRef attrOut As UInteger) As Integer
    Declare Unicode Function SHGetFileInfo Lib "shell32.dll" Alias "SHGetFileInfoW" (ByVal pidl As IntPtr, ByVal attrs As UInteger, ByRef fi As SHFILEINFO, ByVal cb As UInteger, ByVal flags As UInteger) As IntPtr
    Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal p As IntPtr)
    Declare Unicode Function SHGetFileInfoPath Lib "shell32.dll" Alias "SHGetFileInfoW" (ByVal path As String, ByVal attrs As UInteger, ByRef fi As SHFILEINFO, ByVal cb As UInteger, ByVal flags As UInteger) As IntPtr
    Declare Unicode Function SHCreateItemFromParsingName Lib "shell32.dll" (ByVal path As String, ByVal pbc As IntPtr, ByRef riid As Guid, ByRef ppv As IntPtr) As Integer
    Declare Function DeleteObject Lib "gdi32.dll" (ByVal h As IntPtr) As Boolean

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
        EN("info") = "Icons on desktop: {0}  |  Resolution: {1}"
        EN("infoErr") = "Could not read the desktop."
        EN("btnBackup") = "Save positions"
        EN("btnRestore") = "Restore selected"
        EN("btnBrowse") = "Restore from file..."
        EN("btnFolder") = "Open folder"
        EN("btnDelete") = "Delete selected"
        EN("btnLang") = "Ελληνικά"
        EN("btnZoom") = "Enlarge preview"
        EN("colFile") = "File"
        EN("colDate") = "Date"
        EN("colCount") = "Icons"
        EN("colRes") = "Resolution"
        EN("logFolder") = "Backup folder: {0}"
        EN("logSaved") = "Saved {0} icons: {1}"
        EN("logRestore") = "Restored: {0} icons moved.{1}"
        EN("logMissing") = " ({0} icons from the backup are no longer on the desktop.)"
        EN("logDeleted") = "Deleted: {0}"
        EN("logError") = "ERROR: {0}"
        EN("errTitle") = "Error"
        EN("noIcons") = "No icons were found on the desktop."
        EN("autoArr") = "'Auto arrange icons' is turned on. Right-click the desktop > View > Auto arrange icons (it must be unchecked) and try again."
        EN("confirm") = "Restore positions from:" & vbLf & "{0}" & vbLf & vbLf & "A backup of the current positions will be made first."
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
        EN("btnAbout") = "About"
        EN("aboutTitle") = "About"
        EN("aboutText") = "Desktop Icon Positions {0}" & vbLf & vbLf & "Saves the positions of your desktop icons and restores them when needed." & vbLf & vbLf & "Portable: backups and settings are stored next to the program, in:" & vbLf & "{1}" & vbLf & vbLf & "Error log: {2}"
        EN("errNoList") = "The desktop icon list was not found."
        EN("errNoLv") = "The desktop SysListView32 was not found."
        EN("err64") = "64-bit Windows is required."
        EN("errProc") = "Cannot access the Explorer process."

        EL("title") = "Θέσεις εικονιδίων Desktop"
        EL("info") = "Εικονίδια στην επιφάνεια εργασίας: {0}  |  Ανάλυση: {1}"
        EL("infoErr") = "Σφάλμα ανάγνωσης της επιφάνειας εργασίας."
        EL("btnBackup") = "Αποθήκευση θέσεων"
        EL("btnRestore") = "Επαναφορά επιλεγμένου"
        EL("btnBrowse") = "Επαναφορά από αρχείο..."
        EL("btnFolder") = "Άνοιγμα φακέλου"
        EL("btnDelete") = "Διαγραφή επιλεγμένου"
        EL("btnLang") = "English"
        EL("btnZoom") = "Μεγέθυνση προεπισκόπησης"
        EL("colFile") = "Αρχείο"
        EL("colDate") = "Ημερομηνία"
        EL("colCount") = "Εικονίδια"
        EL("colRes") = "Ανάλυση"
        EL("logFolder") = "Φάκελος backup: {0}"
        EL("logSaved") = "Αποθηκεύτηκαν {0} εικονίδια: {1}"
        EL("logRestore") = "Επαναφορά: μετακινήθηκαν {0} εικονίδια.{1}"
        EL("logMissing") = " ({0} του backup δεν υπάρχουν πια στην επιφάνεια εργασίας.)"
        EL("logDeleted") = "Διαγράφηκε: {0}"
        EL("logError") = "ΣΦΑΛΜΑ: {0}"
        EL("errTitle") = "Σφάλμα"
        EL("noIcons") = "Δεν βρέθηκαν εικονίδια στην επιφάνεια εργασίας."
        EL("autoArr") = "Είναι ενεργό το 'Αυτόματη τακτοποίηση εικονιδίων'. Κάνε δεξί κλικ στην επιφάνεια εργασίας > Προβολή > Αυτόματη τακτοποίηση εικονιδίων (να είναι απενεργοποιημένο) και ξαναδοκίμασε."
        EL("confirm") = "Επαναφορά θέσεων από:" & vbLf & "{0}" & vbLf & vbLf & "Πριν την επαναφορά θα γίνει αυτόματο backup των τωρινών θέσεων."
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
        EL("btnAbout") = "Σχετικά"
        EL("aboutTitle") = "Σχετικά"
        EL("aboutText") = "Desktop Icon Positions {0}" & vbLf & vbLf & "Αποθηκεύει τις θέσεις των εικονιδίων της επιφάνειας εργασίας και τις επαναφέρει όταν χρειάζεται." & vbLf & vbLf & "Φορητό: τα backups και οι ρυθμίσεις αποθηκεύονται δίπλα στο πρόγραμμα, στον φάκελο:" & vbLf & "{1}" & vbLf & vbLf & "Αρχείο σφαλμάτων: {2}"
        EL("errNoList") = "Δεν βρέθηκε η λίστα εικονιδίων της επιφάνειας εργασίας."
        EL("errNoLv") = "Δεν βρέθηκε το SysListView32 του Desktop."
        EL("err64") = "Απαιτούνται 64-bit Windows."
        EL("errProc") = "Αδυναμία πρόσβασης στη διεργασία του Explorer."
    End Sub

    Public Shared Function T(ByVal key As String, ByVal ParamArray args() As Object) As String
        Dim d As Dictionary(Of String, String) = EN
        If Lang = "el" Then d = EL
        Dim f As String = Nothing
        If Not d.TryGetValue(key, f) Then Return key
        If args IsNot Nothing AndAlso args.Length > 0 Then Return String.Format(f, args)
        Return f
    End Function
End Class

' =====================================================================
'  Data classes and JSON helpers
' =====================================================================
Friend Class IconInfo
    Public Name As String
    Public Key As String
    Public X As Integer
    Public Y As Integer
    Public Png As String
    Public ImgIdx As Integer = -1
End Class

' Two icons can share a display name. The second one gets the key "Name|2", the third "Name|3", ...
' (file names cannot contain "|", so the key never clashes with a real name). The order of the
' list is what tells them apart, and it is the same when saving and when restoring.
Friend NotInheritable Class IconKeys
    Public Shared Sub Assign(ByVal icons As List(Of IconInfo))
        Dim seen As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        For Each ic As IconInfo In icons
            Dim n As Integer = 0
            seen.TryGetValue(ic.Name, n)
            n += 1
            seen(ic.Name) = n
            If n = 1 Then
                ic.Key = ic.Name
            Else
                ic.Key = ic.Name & "|" & n.ToString()
            End If
        Next
    End Sub
End Class

Friend Class BackupData
    Public FilePath As String
    Public Res As String = "1920x1080"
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

Friend NotInheritable Class AppInfo
    Public Const Version As String = "1.2"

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

    Public Shared Function ScreenText() As String
        Dim b As Rectangle = Screen.PrimaryScreen.Bounds
        Return b.Width.ToString() & "x" & b.Height.ToString()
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
        Dim b As New BackupData()
        b.FilePath = fp
        If d Is Nothing Then Return b
        Dim res As String = Json.GetStr(d, "Screen")
        If Not String.IsNullOrEmpty(res) Then b.Res = res
        b.Created = Json.GetStr(d, "Created")
        If d.ContainsKey("Icons") Then
            Dim arr As System.Collections.IEnumerable = TryCast(d("Icons"), System.Collections.IEnumerable)
            If arr IsNot Nothing Then
                For Each o As Object In arr
                    Dim e As Dictionary(Of String, Object) = TryCast(o, Dictionary(Of String, Object))
                    If e IsNot Nothing Then
                        Dim ic As New IconInfo()
                        ic.Name = Json.GetStr(e, "Name")
                        ic.X = Json.GetInt(e, "X")
                        ic.Y = Json.GetInt(e, "Y")
                        If ic.Name IsNot Nothing Then b.Icons.Add(ic)
                    End If
                Next
            End If
        End If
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
        IconKeys.Assign(b.Icons)
        Return b
    End Function

    ' refreshIcons = False reuses the pictures already in icons.cache (used for Pre-restore and automatic backups);
    ' a manual backup refreshes every picture, so fixes to shortcuts and thumbnails are picked up.
    Public Shared Function SaveBackup(ByVal prefix As String, Optional ByVal refreshIcons As Boolean = True, Optional ByVal preloaded As List(Of IconInfo) = Nothing) As String
        Dim icons As List(Of IconInfo) = preloaded
        If icons Is Nothing Then icons = DeskIcons.GetIcons(True)
        If icons.Count = 0 Then Throw New Exception(Loc.T("noIcons"))
        LastSavedCount = icons.Count
        DeskIcons.ApplyShellIcons(icons, Not refreshIcons)
        If Not Directory.Exists(BackupDir) Then Directory.CreateDirectory(BackupDir)
        Dim fp As String = Path.Combine(BackupDir, String.Format("{0} {1}.json", prefix, DateTime.Now.ToString("yyyyMMdd_HHmmss")))
        Dim items As New List(Of Object)
        For Each ic As IconInfo In icons
            Dim e As New Dictionary(Of String, Object)
            e("Name") = ic.Name
            e("X") = ic.X
            e("Y") = ic.Y
            items.Add(e)
        Next
        Dim o As New Dictionary(Of String, Object)
        o("Created") = DateTime.Now.ToString("s")
        o("Screen") = ScreenText()
        o("Icons") = items
        Try
            Dim lay As LayoutInfo = DeskIcons.GetLayout()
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

    Public Shared Sub Load()
        If System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName = "el" Then
            Loc.Lang = "el"
        Else
            Loc.Lang = "en"
        End If
        Try
            If Not File.Exists(Store.SettingsPath) Then Return
            Dim d As Dictionary(Of String, Object) = Json.ReadObject(Store.SettingsPath)
            If d Is Nothing Then Return
            Dim l As String = Json.GetStr(d, "Lang")
            If l = "en" OrElse l = "el" Then Loc.Lang = l
            If d.ContainsKey("ShowDiff") AndAlso d("ShowDiff") IsNot Nothing Then ShowDiff = Convert.ToBoolean(d("ShowDiff"))
            If d.ContainsKey("Maximized") AndAlso d("Maximized") IsNot Nothing Then Maximized = Convert.ToBoolean(d("Maximized"))
            Dim w As Integer = Json.GetInt(d, "Width")
            Dim h As Integer = Json.GetInt(d, "Height")
            If w > 0 AndAlso h > 0 Then
                SavedBounds = New Rectangle(Json.GetInt(d, "Left"), Json.GetInt(d, "Top"), w, h)
                HasBounds = True
            End If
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
'  Desktop icon access (Explorer's SysListView32)
' =====================================================================
Friend NotInheritable Class DeskIcons
    Private Const LVM_GETITEMCOUNT As Integer = &H1004
    Private Const LVM_SETITEMPOSITION As Integer = &H100F
    Private Const LVM_GETITEMPOSITION As Integer = &H1010
    Private Const LVM_GETITEMTEXTW As Integer = &H1073
    Private Const LVM_GETITEMW As Integer = &H104B
    Private Const LVM_GETVIEW As Integer = &H108F
    Private Const LVM_GETITEMSPACING As Integer = &H1033
    Private Const LVM_GETITEMRECT As Integer = &H100E

    Private Shared Function FindListView() As IntPtr
        Dim def As IntPtr = Native.FindWindowEx(Native.FindWindow("Progman", Nothing), IntPtr.Zero, "SHELLDLL_DefView", Nothing)
        If def = IntPtr.Zero Then
            Dim w As IntPtr = IntPtr.Zero
            Do
                w = Native.FindWindowEx(IntPtr.Zero, w, "WorkerW", Nothing)
                If w = IntPtr.Zero Then Exit Do
                def = Native.FindWindowEx(w, IntPtr.Zero, "SHELLDLL_DefView", Nothing)
                If def <> IntPtr.Zero Then Exit Do
            Loop
        End If
        If def = IntPtr.Zero Then Throw New Exception(Loc.T("errNoList"))
        Dim lv As IntPtr = Native.FindWindowEx(def, IntPtr.Zero, "SysListView32", Nothing)
        If lv = IntPtr.Zero Then Throw New Exception(Loc.T("errNoLv"))
        Return lv
    End Function

    Public Shared Function AutoArrangeOn() As Boolean
        Return (Native.GetWindowLong(FindListView(), -16) And &H100) <> 0
    End Function

    Private Shared Function IconToPng(ByVal himl As IntPtr, ByVal idx As Integer) As String
        Dim h As IntPtr = Native.ImageList_GetIcon(himl, idx, 0)
        If h = IntPtr.Zero Then Return Nothing
        Dim result As String = Nothing
        Try
            Using ic As Icon = Icon.FromHandle(h)
                Using bmp As Bitmap = ic.ToBitmap()
                    Using ms As New MemoryStream()
                        bmp.Save(ms, ImageFormat.Png)
                        result = Convert.ToBase64String(ms.ToArray())
                    End Using
                End Using
            End Using
        Catch
            result = Nothing
        Finally
            Native.DestroyIcon(h)
        End Try
        Return result
    End Function

    Private Shared Function ItemRect(ByVal lv As IntPtr, ByVal proc As IntPtr, ByVal addr As Long, ByVal code As Integer) As Integer()
        Dim rc(15) As Byte
        BitConverter.GetBytes(code).CopyTo(rc, 0)
        Dim rd As IntPtr = IntPtr.Zero
        Native.WriteProcessMemory(proc, New IntPtr(addr), rc, 16, rd)
        If Native.SendMessage(lv, LVM_GETITEMRECT, IntPtr.Zero, New IntPtr(addr)) = IntPtr.Zero Then Return Nothing
        Native.ReadProcessMemory(proc, New IntPtr(addr), rc, 16, rd)
        Return New Integer() {BitConverter.ToInt32(rc, 0), BitConverter.ToInt32(rc, 4), BitConverter.ToInt32(rc, 8), BitConverter.ToInt32(rc, 12)}
    End Function

    ' Exact cell size, icon size and offsets of the desktop grid, so the preview can match it
    Public Shared Function GetLayout() As LayoutInfo
        If IntPtr.Size <> 8 Then Return Nothing
        Dim lv As IntPtr = FindListView()
        Dim count As Integer = Native.SendMessage(lv, LVM_GETITEMCOUNT, IntPtr.Zero, IntPtr.Zero).ToInt32()
        If count <= 0 Then Return Nothing
        Dim view As Integer = Native.SendMessage(lv, LVM_GETVIEW, IntPtr.Zero, IntPtr.Zero).ToInt32()
        Dim small As Integer = 0
        If view = 2 Then small = 1
        Dim sp As Long = Native.SendMessage(lv, LVM_GETITEMSPACING, New IntPtr(small), IntPtr.Zero).ToInt64()
        Dim lay As New LayoutInfo()
        lay.CellW = CInt(sp And 65535L)
        lay.CellH = CInt((sp >> 16) And 65535L)

        Dim pid As UInteger = 0
        Native.GetWindowThreadProcessId(lv, pid)
        Dim proc As IntPtr = Native.OpenProcess(&H8UI Or &H10UI Or &H20UI, False, pid)
        If proc = IntPtr.Zero Then Return Nothing
        Dim mem As IntPtr = Native.VirtualAllocEx(proc, IntPtr.Zero, New UIntPtr(4096UL), &H3000UI, &H4UI)
        Try
            Dim b As Long = mem.ToInt64()
            Dim rd As IntPtr = IntPtr.Zero
            Native.SendMessage(lv, LVM_GETITEMPOSITION, IntPtr.Zero, mem)
            Dim pb(7) As Byte
            Native.ReadProcessMemory(proc, mem, pb, 8, rd)
            Dim px As Integer = BitConverter.ToInt32(pb, 0)
            Dim py As Integer = BitConverter.ToInt32(pb, 4)
            Dim ir As Integer() = ItemRect(lv, proc, b + 64L, 1)
            Dim lr As Integer() = ItemRect(lv, proc, b + 64L, 2)
            If ir IsNot Nothing Then
                lay.IconW = ir(2) - ir(0)
                lay.IconH = ir(3) - ir(1)
                lay.IconDX = ir(0) - px
                lay.IconDY = ir(1) - py
            End If
            If lr IsNot Nothing Then lay.LabelDY = lr(1) - py
        Finally
            Native.VirtualFreeEx(proc, mem, UIntPtr.Zero, &H8000UI)
            Native.CloseHandle(proc)
        End Try
        If lay.CellW <= 0 OrElse lay.CellH <= 0 OrElse lay.IconW <= 0 OrElse lay.IconH <= 0 Then Return Nothing
        If lay.LabelDY <= 0 Then lay.LabelDY = lay.IconDY + lay.IconH + 1
        Return lay
    End Function

    Public Shared Function GetIcons(ByVal withIcons As Boolean) As List(Of IconInfo)
        If IntPtr.Size <> 8 Then Throw New Exception(Loc.T("err64"))
        Dim lv As IntPtr = FindListView()
        Dim pid As UInteger = 0
        Native.GetWindowThreadProcessId(lv, pid)
        Dim proc As IntPtr = Native.OpenProcess(&H8UI Or &H10UI Or &H20UI, False, pid)
        If proc = IntPtr.Zero Then Throw New Exception(Loc.T("errProc"))
        Dim mem As IntPtr = Native.VirtualAllocEx(proc, IntPtr.Zero, New UIntPtr(4096UL), &H3000UI, &H4UI)

        Dim result As New List(Of IconInfo)
        Try
            Dim count As Integer = Native.SendMessage(lv, LVM_GETITEMCOUNT, IntPtr.Zero, IntPtr.Zero).ToInt32()
            Dim b As Long = mem.ToInt64()
            Dim rd As IntPtr = IntPtr.Zero
            For i As Integer = 0 To count - 1
                ' Position
                Native.SendMessage(lv, LVM_GETITEMPOSITION, New IntPtr(i), mem)
                Dim pb(7) As Byte
                Native.ReadProcessMemory(proc, mem, pb, 8, rd)

                ' Name (LVITEM x64 at mem+64, text buffer at mem+256)
                Dim lvi(127) As Byte
                BitConverter.GetBytes(1).CopyTo(lvi, 0)
                BitConverter.GetBytes(i).CopyTo(lvi, 4)
                BitConverter.GetBytes(b + 256L).CopyTo(lvi, 24)
                BitConverter.GetBytes(260).CopyTo(lvi, 32)
                Native.WriteProcessMemory(proc, New IntPtr(b + 64L), lvi, lvi.Length, rd)
                Native.SendMessage(lv, LVM_GETITEMTEXTW, New IntPtr(i), New IntPtr(b + 64L))
                Dim tb(519) As Byte
                Native.ReadProcessMemory(proc, New IntPtr(b + 256L), tb, 520, rd)
                Dim nm As String = Encoding.Unicode.GetString(tb)
                Dim z As Integer = nm.IndexOf(ChrW(0))
                If z >= 0 Then nm = nm.Substring(0, z)

                Dim ic As New IconInfo()
                ic.Name = nm
                ic.X = BitConverter.ToInt32(pb, 0)
                ic.Y = BitConverter.ToInt32(pb, 4)

                If withIcons Then
                    Try
                        Dim l2(127) As Byte
                        BitConverter.GetBytes(2).CopyTo(l2, 0)
                        BitConverter.GetBytes(i).CopyTo(l2, 4)
                        Native.WriteProcessMemory(proc, New IntPtr(b + 64L), l2, l2.Length, rd)
                        If Native.SendMessage(lv, LVM_GETITEMW, IntPtr.Zero, New IntPtr(b + 64L)) <> IntPtr.Zero Then
                            Dim r2(127) As Byte
                            Native.ReadProcessMemory(proc, New IntPtr(b + 64L), r2, 128, rd)
                            Dim img As Integer = BitConverter.ToInt32(r2, 36)
                            ic.ImgIdx = img   ' only the index: the picture is made later, and only if it is needed
                        End If
                    Catch
                    End Try
                End If
                result.Add(ic)
            Next
        Finally
            Native.VirtualFreeEx(proc, mem, UIntPtr.Zero, &H8000UI)
            Native.CloseHandle(proc)
        End Try
        IconKeys.Assign(result)
        Return result
    End Function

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

        Dim map As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        Try
            Dim shell As Object = CreateObject("Shell.Application")
            Dim folder As Object = shell.NameSpace(0)
            Dim seenShell As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For Each it As Object In folder.Items()
                Dim n As String = Convert.ToString(it.Name)
                Dim occ As Integer = 0
                seenShell.TryGetValue(n, occ)
                occ += 1
                seenShell(n) = occ
                Dim k As String = n
                If occ > 1 Then k = n & "|" & occ.ToString()
                If Not map.ContainsKey(k) Then map(k) = Convert.ToString(it.Path)
            Next
        Catch ex As Exception
            ErrorLog.Write("The desktop items could not be listed", ex)
        End Try

        Dim himl As IntPtr = IntPtr.Zero
        Try
            Dim iid As New Guid("46EB5926-582E-4017-9FDF-E8998DAA0950")
            If Native.SHGetImageList(2, iid, himl) <> 0 Then Return
            For Each ic As IconInfo In todo
                Dim target As String = Nothing
                If Not map.TryGetValue(ic.Key, target) Then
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

            ' Last resort: the picture the desktop list itself reports for the icons the shell could not give
            For Each ic As IconInfo In todo
                If ic.Png Is Nothing AndAlso ic.ImgIdx >= 0 Then ic.Png = IconToPng(himl, ic.ImgIdx)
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

    ' Returns how many icons were moved
    Public Shared Function SetIcons(ByVal saved As List(Of IconInfo)) As Integer
        Dim cur As List(Of IconInfo) = GetIcons(False)
        Dim lv As IntPtr = FindListView()
        Dim idx As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        For k As Integer = 0 To cur.Count - 1
            If Not idx.ContainsKey(cur(k).Key) Then idx(cur(k).Key) = k
        Next
        Dim moved As Integer = 0
        For Each s As IconInfo In saved
            Dim pos As Integer = 0
            If idx.TryGetValue(s.Key, pos) Then
                Dim lp As Integer = ((s.Y And &HFFFF) << 16) Or (s.X And &HFFFF)
                Native.SendMessage(lv, LVM_SETITEMPOSITION, New IntPtr(pos), New IntPtr(lp))
                moved += 1
            End If
        Next
        Return moved
    End Function
End Class

' =====================================================================
'  Comparison between a backup and the current desktop
' =====================================================================
Friend NotInheritable Class Diff
    Public Shared Function CurrentMap() As Dictionary(Of String, IconInfo)
        Try
            Dim m As New Dictionary(Of String, IconInfo)(StringComparer.OrdinalIgnoreCase)
            For Each c As IconInfo In DeskIcons.GetIcons(False)
                If Not m.ContainsKey(c.Key) Then m(c.Key) = c
            Next
            If m.Count = 0 Then Return Nothing
            Return m
        Catch
            Return Nothing
        End Try
    End Function

    ' 0 = same, 1 = moved, 2 = not on the desktop now
    Public Shared Function StateOf(ByVal ic As IconInfo, ByVal cur As Dictionary(Of String, IconInfo)) As Integer
        Dim c As IconInfo = Nothing
        If Not cur.TryGetValue(ic.Key, c) Then Return 2
        If c.X <> ic.X OrElse c.Y <> ic.Y Then Return 1
        Return 0
    End Function

    Public Shared Function Compute(ByVal data As BackupData, ByVal cur As Dictionary(Of String, IconInfo)) As DiffStats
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
                cur = DeskIcons.GetIcons(False).Count
            Catch
                cur = 0
            End Try
            If cur > 0 AndAlso cur = prev Then Exit For
            prev = cur
            System.Threading.Thread.Sleep(3000)
        Next
        If cur <= 0 Then Return

        ' Skip if nothing changed since the latest automatic backup
        Dim nowIcons As List(Of IconInfo) = DeskIcons.GetIcons(True)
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
    Public Cur As Dictionary(Of String, IconInfo)
    Public Stats As DiffStats
    Public CurLayout As LayoutInfo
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
                    DrawHint(g, w, h)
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

    Private Shared Sub DrawHint(ByVal g As Graphics, ByVal w As Integer, ByVal h As Integer)
        Using f As New Font("Segoe UI", 10.0F)
            Using b As New SolidBrush(Color.FromArgb(150, 155, 165))
                Using sf As New StringFormat()
                    sf.Alignment = StringAlignment.Center
                    sf.LineAlignment = StringAlignment.Center
                    g.DrawString(Loc.T("previewHint"), f, b, New RectangleF(10.0F, 0.0F, CSng(w - 20), CSng(h)), sf)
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
        ' Exact desktop geometry: from the backup, else from the current desktop, else estimated
        Dim lay As LayoutInfo = st.Data.Layout
        If lay Is Nothing Then lay = st.CurLayout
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
        Dim showLabels As Boolean = (fontPx >= 6)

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
                    Dim cn As IconInfo = st.Cur(ic.Key)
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
                Dim mgS As Double = 6 * scale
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
'  Main window
' =====================================================================
Friend Class MainForm
    Inherits Form

    Private Const RunKeyPath As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const RunName As String = "DesktopIconPositionsAutoBackup"

    Private pnlTop As Panel
    Private lblInfo As Label
    Private btnBackup As Button
    Private btnRestore As Button
    Private btnBrowse As Button
    Private btnZoom As Button
    Private btnLang As Button
    Private btnAbout As Button
    Private split As SplitContainer
    Private lvBackups As ListView
    Private pnlLeftBottom As Panel
    Private btnFolder As Button
    Private btnDelete As Button
    Private chkAuto As CheckBox
    Private txtLog As TextBox
    Private picPreview As PictureBox
    Private pnlCap As Panel
    Private lblCap As Label
    Private chkDiff As CheckBox
    Private tip As ToolTip

    Private st As New PreviewState()
    Private lastPrev As DateTime = DateTime.Now
    Private suppress As Boolean = False
    Private redrawTimer As Timer
    Private lastRedraw As DateTime = DateTime.MinValue
    Private redrawFailed As Boolean = False
    Private cachedPath As String = ""
    Private cachedStamp As DateTime = DateTime.MinValue
    Private ReadOnly metaCache As New Dictionary(Of String, String())

    Public Sub New()
        Me.ClientSize = New Size(1200, 620)
        Me.MinimumSize = New Size(860, 520)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.Font = New Font("Segoe UI", 9.5F)
        Dim ico2 As Icon = AppInfo.WindowIcon()
        If ico2 IsNot Nothing Then Me.Icon = ico2

        st.ShowDiff = AppSettings.ShowDiff
        BuildUi()
        WireEvents()
        RestoreWindow()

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

        ' Top bar
        pnlTop = New Panel()
        pnlTop.Dock = DockStyle.Top
        pnlTop.Height = 90
        lblInfo = New Label()
        lblInfo.Location = New Point(15, 10)
        lblInfo.Size = New Size(1100, 22)
        btnBackup = MakeButton(15, 40, 160, 36)
        btnRestore = MakeButton(185, 40, 180, 36)
        btnBrowse = MakeButton(375, 40, 190, 36)
        btnZoom = MakeButton(575, 40, 190, 36)
        btnLang = MakeButton(1095, 40, 90, 36)
        btnAbout = MakeButton(995, 40, 90, 36)
        pnlTop.Controls.AddRange(New Control() {lblInfo, btnBackup, btnRestore, btnBrowse, btnZoom, btnAbout, btnLang})

        ' Splitter: left = backups, right = preview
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
        lvBackups.Columns.Add("", 260)
        lvBackups.Columns.Add("", 175)
        lvBackups.Columns.Add("", 75)
        lvBackups.Columns.Add("", 95)

        pnlLeftBottom = New Panel()
        pnlLeftBottom.Dock = DockStyle.Bottom
        pnlLeftBottom.Height = 215
        btnFolder = MakeButton(0, 8, 150, 30)
        btnDelete = MakeButton(160, 8, 180, 30)
        chkAuto = New CheckBox()
        chkAuto.Location = New Point(0, 46)
        chkAuto.Size = New Size(420, 24)
        chkAuto.Checked = AutoEnabled()
        txtLog = New TextBox()
        txtLog.Multiline = True
        txtLog.ReadOnly = True
        txtLog.ScrollBars = ScrollBars.Vertical
        txtLog.Location = New Point(0, 78)
        txtLog.Size = New Size(420, 128)
        pnlLeftBottom.Controls.AddRange(New Control() {btnFolder, btnDelete, chkAuto, txtLog})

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

        ' Fill controls are added first, edge-docked ones after them
        split.Panel1.Controls.Add(lvBackups)
        split.Panel1.Controls.Add(pnlLeftBottom)
        split.Panel2.Controls.Add(picPreview)
        split.Panel2.Controls.Add(pnlCap)
        Me.Controls.Add(split)
        Me.Controls.Add(pnlTop)

        PreviewUi.AttachHover(picPreview, tip)

        redrawTimer = New Timer()
        redrawTimer.Interval = 40
        AddHandler redrawTimer.Tick, Sub(s As Object, e As EventArgs)
                                         redrawTimer.Stop()
                                         DoRedraw()
                                     End Sub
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

    Private Sub WireEvents()
        AddHandler pnlTop.Resize, Sub(s As Object, e As EventArgs) LayoutTop()
        AddHandler pnlLeftBottom.Resize, Sub(s As Object, e As EventArgs) LayoutLeftBottom()
        AddHandler btnLang.Click, Sub(s As Object, e As EventArgs) ToggleLang()
        AddHandler btnAbout.Click, Sub(s As Object, e As EventArgs) OnAbout()
        AddHandler btnBackup.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnBackup)
        AddHandler btnRestore.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnRestore)
        AddHandler btnBrowse.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnBrowse)
        AddHandler btnZoom.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnZoom)
        AddHandler picPreview.DoubleClick, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnZoom)
        AddHandler picPreview.SizeChanged, Sub(s As Object, e As EventArgs) ScheduleRedraw()
        AddHandler lvBackups.SelectedIndexChanged, Sub(s As Object, e As EventArgs) OnSelectionChanged()
        AddHandler lvBackups.DoubleClick, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnRestore)
        AddHandler btnFolder.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnFolder)
        AddHandler btnDelete.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnDelete)
        AddHandler chkAuto.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnAuto)
        AddHandler chkDiff.Click, Sub(s As Object, e As EventArgs) RunSafe(AddressOf OnDiff)
        AddHandler Me.Shown, Sub(s As Object, e As EventArgs) OnShownInit()
        AddHandler Me.Activated, Sub(s As Object, e As EventArgs) OnActivatedRefresh()
        LayoutTop()
        LayoutLeftBottom()
    End Sub

    Private Sub LayoutTop()
        lblInfo.Width = Math.Max(100, pnlTop.ClientSize.Width - 30)
        btnLang.Left = pnlTop.ClientSize.Width - btnLang.Width - 15
        btnAbout.Left = btnLang.Left - btnAbout.Width - 8
    End Sub

    Private Sub LayoutLeftBottom()
        Dim w As Integer = Math.Max(100, pnlLeftBottom.ClientSize.Width)
        chkAuto.Width = w
        txtLog.Width = w
        txtLog.Height = Math.Max(40, pnlLeftBottom.ClientSize.Height - txtLog.Top)
    End Sub

    Private Sub RestoreWindow()
        If AppSettings.HasBounds Then
            Dim vis As Boolean = False
            For Each sc As Screen In Screen.AllScreens
                If sc.WorkingArea.IntersectsWith(AppSettings.SavedBounds) Then vis = True
            Next
            If vis AndAlso AppSettings.SavedBounds.Width >= 860 AndAlso AppSettings.SavedBounds.Height >= 520 Then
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
        Dim sd As Integer = 660
        If AppSettings.Splitter > 0 Then sd = AppSettings.Splitter
        Try
            split.SplitterDistance = sd
        Catch
            Try
                split.SplitterDistance = 660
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
            Json.WriteObject(Store.SettingsPath, o)
        Catch
            ' Portable mode: if the program folder is read-only, settings are simply not saved.
        End Try
    End Sub

    ' ---------------------------------------------------------------
    Private Sub Log(ByVal msg As String)
        txtLog.AppendText(String.Format("[{0}] {1}{2}", DateTime.Now.ToString("HH:mm:ss"), msg, vbCrLf))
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

    Private Sub ToggleLang()
        If Loc.Lang = "en" Then
            Loc.Lang = "el"
        Else
            Loc.Lang = "en"
        End If
        ApplyLang(True)
    End Sub

    Private Sub ApplyLang(ByVal refreshPreview As Boolean)
        Me.Text = Loc.T("title")
        btnBackup.Text = Loc.T("btnBackup")
        btnRestore.Text = Loc.T("btnRestore")
        btnBrowse.Text = Loc.T("btnBrowse")
        btnZoom.Text = Loc.T("btnZoom")
        btnFolder.Text = Loc.T("btnFolder")
        btnDelete.Text = Loc.T("btnDelete")
        btnLang.Text = Loc.T("btnLang")
        btnAbout.Text = Loc.T("btnAbout")
        chkAuto.Text = Loc.T("chkAuto")
        chkDiff.Text = Loc.T("chkDiff")
        lvBackups.Columns(0).Text = Loc.T("colFile")
        lvBackups.Columns(1).Text = Loc.T("colDate")
        lvBackups.Columns(2).Text = Loc.T("colCount")
        lvBackups.Columns(3).Text = Loc.T("colRes")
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
            lblInfo.Text = Loc.T("info", DeskIcons.GetIcons(False).Count, Store.ScreenText())
        Catch
            lblInfo.Text = Loc.T("infoErr")
        End Try
    End Sub

    ' ---------------------------------------------------------------
    '  List and preview
    ' ---------------------------------------------------------------
    Private Sub RefreshList()
        suppress = True
        lvBackups.BeginUpdate()
        lvBackups.Items.Clear()
        For Each fi As FileInfo In Store.ListBackups("*.json")
            Dim key As String = fi.FullName & "|" & fi.LastWriteTimeUtc.Ticks.ToString()
            Dim meta As String() = Nothing
            If Not metaCache.TryGetValue(key, meta) Then
                meta = New String() {"?", "?"}
                Try
                    Dim d As BackupData = Store.ReadBackup(fi.FullName)
                    meta(0) = d.Res
                    meta(1) = d.Icons.Count.ToString()
                Catch
                End Try
                metaCache(key) = meta
            End If
            Dim it As New ListViewItem(fi.Name)
            it.SubItems.Add(fi.LastWriteTime.ToString("dd/MM/yyyy HH:mm:ss"))
            it.SubItems.Add(meta(1))
            it.SubItems.Add(meta(0))
            it.Tag = fi.FullName
            lvBackups.Items.Add(it)
        Next
        lvBackups.EndUpdate()
        suppress = False
        If lvBackups.Items.Count > 0 Then
            ' selecting the first item triggers the preview update
            lvBackups.Items(0).Selected = True
        Else
            RunSafe(AddressOf UpdatePreview)
        End If
    End Sub

    Private Sub OnSelectionChanged()
        If suppress OrElse lvBackups.SelectedItems.Count = 0 Then Return
        RunSafe(AddressOf UpdatePreview)
    End Sub

    Private Sub UpdatePreview()
        IconCache.Load()
        lastPrev = DateTime.Now
        If lvBackups.SelectedItems.Count = 0 Then
            st.Data = Nothing
            st.Stats = Nothing
            st.Title = ""
            lblCap.Text = ""
        Else
            Dim fp As String = Convert.ToString(lvBackups.SelectedItems(0).Tag)
            Dim stamp As DateTime = File.GetLastWriteTimeUtc(fp)
            Dim d As BackupData = Nothing
            If st.Data IsNot Nothing AndAlso cachedPath = fp AndAlso cachedStamp = stamp Then
                d = st.Data
            Else
                Try
                    d = Store.ReadBackup(fp)
                    cachedPath = fp
                    cachedStamp = stamp
                Catch ex As Exception
                    ErrorLog.Write("Backup could not be read: " & fp, ex)
                End Try
            End If
            If d Is Nothing Then
                st.Data = Nothing
                st.Stats = Nothing
                st.Title = ""
                lblCap.Text = ""
                RedrawPreview()
                Return
            End If
            st.Data = d
            st.Title = Path.GetFileName(fp)
            Dim cap As String = Loc.T("previewCap", st.Title, d.Icons.Count, d.Res)
            st.Cur = Diff.CurrentMap()
            st.CurLayout = Nothing
            Try
                st.CurLayout = DeskIcons.GetLayout()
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

    ' ---------------------------------------------------------------
    '  Actions
    ' ---------------------------------------------------------------
    Private Sub OnBackup()
        Dim fp As String = Store.SaveBackup("Icons")
        Dim n As Integer = Store.LastSavedCount
        Log(Loc.T("logSaved", n, Path.GetFileName(fp)))
        If DeskIcons.LastNotes.Count > 0 Then
            Log(Loc.T("logIconNotes", String.Join(", ", DeskIcons.LastNotes.Take(8).ToArray())))
            ErrorLog.Note("Icons without an exact picture: " & String.Join(", ", DeskIcons.LastNotes.ToArray()))
        End If
        RefreshList()
        UpdateInfo()
    End Sub

    Private Sub OnRestore()
        If lvBackups.SelectedItems.Count = 0 Then
            MessageBox.Show(Me, Loc.T("selectFirst"), Loc.T("restoreT"))
            Return
        End If
        DoRestore(Convert.ToString(lvBackups.SelectedItems(0).Tag))
    End Sub

    Private Sub OnBrowse()
        Using dlg As New OpenFileDialog()
            dlg.Filter = Loc.T("filter")
            If Directory.Exists(Store.BackupDir) Then dlg.InitialDirectory = Store.BackupDir
            If dlg.ShowDialog(Me) = DialogResult.OK Then DoRestore(dlg.FileName)
        End Using
    End Sub

    Private Sub DoRestore(ByVal fp As String)
        If DeskIcons.AutoArrangeOn() Then Throw New Exception(Loc.T("autoArr"))
        Dim d As BackupData = Store.ReadBackup(fp)
        Dim msg As String = Loc.T("confirm", Path.GetFileName(fp))
        Dim cur As Dictionary(Of String, IconInfo) = Diff.CurrentMap()
        If cur IsNot Nothing Then
            Dim sts As DiffStats = Diff.Compute(d, cur)
            If sts.Moved = 0 Then
                MessageBox.Show(Me, Loc.T("nothingToDo"), Loc.T("restoreT"))
                Return
            End If
            msg = msg & vbLf & vbLf & Loc.T("diffSummary", sts.Moved, sts.Same, sts.Missing)
        End If
        If d.Res <> Store.ScreenText() Then msg = msg & Loc.T("resWarn", d.Res, Store.ScreenText())
        If MessageBox.Show(Me, msg, Loc.T("restoreT"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return

        Store.SaveBackup("Pre-restore", False)

        Dim moved As Integer = DeskIcons.SetIcons(d.Icons)
        Dim missing As Integer = d.Icons.Count - moved
        Dim note As String = ""
        If missing > 0 Then note = Loc.T("logMissing", missing)
        Log(Loc.T("logRestore", moved, note))
        RefreshList()
    End Sub

    Private Sub OnZoom()
        If st.Data Is Nothing Then Return
        IconCache.Load()
        Using f As New LargePreviewForm(st, st.Title)
            f.ShowDialog(Me)
        End Using
    End Sub

    Private Sub OnFolder()
        If Not Directory.Exists(Store.BackupDir) Then Directory.CreateDirectory(Store.BackupDir)
        System.Diagnostics.Process.Start("explorer.exe", """" & Store.BackupDir & """")
    End Sub

    Private Sub OnDelete()
        If lvBackups.SelectedItems.Count = 0 Then Return
        Dim fp As String = Convert.ToString(lvBackups.SelectedItems(0).Tag)
        If MessageBox.Show(Me, Loc.T("delConfirm", Path.GetFileName(fp)), Loc.T("delTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning) = DialogResult.Yes Then
            File.Delete(fp)
            Log(Loc.T("logDeleted", Path.GetFileName(fp)))
            RefreshList()
        End If
    End Sub

    Private Sub OnAbout()
        MessageBox.Show(Me, Loc.T("aboutText", AppInfo.Version, Store.BaseDir, ErrorLog.LogPath), Loc.T("aboutTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    Private Sub OnDiff()
        st.ShowDiff = chkDiff.Checked
        UpdatePreview()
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

    Private Sub OnAuto()
        Try
            Using k As RegistryKey = Registry.CurrentUser.OpenSubKey(RunKeyPath, True)
                If chkAuto.Checked Then
                    k.SetValue(RunName, RunValue())
                    Log(Loc.T("logAutoOn"))
                Else
                    k.DeleteValue(RunName, False)
                    Log(Loc.T("logAutoOff"))
                End If
            End Using
        Finally
            chkAuto.Checked = AutoEnabled()
        End Try
    End Sub
End Class
