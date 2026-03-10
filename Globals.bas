Attribute VB_Name = "Globals"
'=================
' Module: Globals
'=================

Option Explicit

'Version
Public Const omtsVersion As String = "5.28.10.3.2026.1037" 'CurrentVersion.Build.Date[dd.mm.yyyy].Time
Public Const omtsName As String = "Outlook Messages Tracking system version"
Public Const omtsAuthor As String = "(C) 2026 by Borizz.K [borizz.k@gmail.com]"
Public mApplicationHeaderString As String
Public Const PR_INTERNET_MESSAGE_ID As String = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
'Version

Private Const SKhsyuMt As Date = #5/24/2026#
Public Const emptyDraftSize As Long = 24467

Public mWmEndSession As Boolean 'SessionHook - Session flag

Public InspectorHandlers As Collection 'Using In ThisOutlookSession
Public mInspectorsCount As Integer

Public READING_CAT As String
Public EDITING_CAT As String
Public TrackingEnabled As Boolean
Public RememberMsgsEnabled As Boolean
Public LogEnabled As Boolean
Public DebugEnabled As Boolean
Public ForwardFirstOpenedAt As Boolean
Public ForwardOpenedAt As Boolean
Public ForwardClosedAt As Boolean
Public EnableOpenedCategorization As Boolean
Public EnableProcessingInForeignMailbox As Boolean
Public DraftsTrackingEnabled As Boolean
Public SavedDraftsTrackingEnabled As Boolean
' --- Parameters for Log rotation ---
Public maxLogSize As Long ' = 1 ' 1 MB for example 'Defined in Globals 'Set in Application_Startup / Settings form
Public maxLogCount As Integer ' = 10 ' Number of rotated files to keep 'Defined in Globals 'Set in Application Startup / Settings form
Public LogRotateCheckInterval As Integer ' = 4 ' Hours ' Defined in Globals 'Set in Application_Startup and Settings file / Settings form
Public lastLogRotateCheck As Date ' Defined in Globals 'Stores the time of the last check of the log file for the need for rotation

Public iniPath As String
Public datPath As String
Public logFilePath As String
Public mDraftToDelete As Outlook.mailItem 'For deleting draft
Public mDraftsToDelete As Collection 'For deleting drafts

Public mMyStore As Outlook.store 'Current Outlook Store

Public eidtmpPath As String
Public mEntryIdNotOpened As String
Public mEntryIdNotOpenedSubj As String
Public mEntryIdNotOpenedDate As String
Public mEntryIdHasFailed As Boolean

Public mWaitBeforeROM As Long
Public mWaitBeforeOmWarnClosed As Long
Public mIsAutoOpened As Boolean
Public mIsAutoOpenedSuccess As Boolean
Public mOpenMessageNumber As Boolean
Public mOpenedMessagesCount As Integer
Public mSkippedMessagesCount As Integer
Public mFailedMessagesCount As Integer

Public mShow_omWarning As Boolean 'Show / Not Show MsgBox at Startup

' === Registry constants ===
Private Const REG_APP As String = "MessagesTracking"
Private Const REG_SECTION As String = "Settings"
Private Const REG_BASE As String = "HKEY_CURRENT_USER\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\MessagesTracking\" 'Settings In addition to INI

Private Declare PtrSafe Function GetPrivateProfileString Lib "kernel32" _
    Alias "GetPrivateProfileStringA" ( _
    ByVal lpAppName As String, _
    ByVal lpKeyName As String, _
    ByVal lpDefault As String, _
    ByVal lpReturnedString As String, _
    ByVal nSize As Long, _
    ByVal lpFileName As String) As Long

Private Declare PtrSafe Function WritePrivateProfileString Lib "kernel32" _
    Alias "WritePrivateProfileStringA" ( _
    ByVal lpAppName As String, _
    ByVal lpKeyName As String, _
    ByVal lpString As String, _
    ByVal lpFileName As String) As Long

Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)

Function IzExWDtX() As Boolean
    IzExWDtX = (Date >= SKhsyuMt)
End Function

Public Sub LoadDefaultSettings()
    'Globally definded in Module: Globals:
    mApplicationHeaderString = omtsName & " " & omtsVersion & ", " & omtsAuthor

    'Globally definded in Module: Globals:
    iniPath = Environ("APPDATA") & "\Microsoft\Outlook\MessagesTracking.ini" 'Settings
    datPath = Environ("APPDATA") & "\Microsoft\Outlook\OpenedMessages.dat" 'Opened messages list (if opened Mail.entryID add to file in Inspector_Activate(), if closed Mail.entryID removed from file in Inspector_Close()- for Remembering opened messages subsystem (under construction)
    logFilePath = Environ("APPDATA") & "\Microsoft\Outlook\MessagesTracking.log" 'Logging
    eidtmpPath = Environ("APPDATA") & "\Microsoft\Outlook\entryid.tmp" 'Entry ID of the message that is currently loading (at startup)
    mEntryIdHasFailed = False

    ' Initialize defaults
    TrackingEnabled = True
    RememberMsgsEnabled = True
    LogEnabled = False
    DebugEnabled = False
    ForwardOpenedAt = False
    ForwardFirstOpenedAt = False
    ForwardClosedAt = False
    EnableOpenedCategorization = True
    EnableProcessingInForeignMailbox = False
    DraftsTrackingEnabled = False
    SavedDraftsTrackingEnabled = False
    maxLogSize = 1
    maxLogCount = 5
    LogRotateCheckInterval = 0 'Default is Disabled

    ' Unicode string for "READING"
    READING_CAT = ChrW$(&H427) & ChrW$(&H418) & ChrW$(&H422) & ChrW$(&H410) & _
                  ChrW$(&H415) & ChrW$(&H422) & ChrW$(&H421) & ChrW$(&H42F)

    ' Unicode string for "EDITING"
    EDITING_CAT = ChrW$(&H420) & ChrW$(&H415) & ChrW$(&H414) & ChrW$(&H410) & _
                  ChrW$(&H41A) & ChrW$(&H422) & ChrW$(&H418) & ChrW$(&H420) & _
                  ChrW$(&H423) & ChrW$(&H415) & ChrW$(&H422) & ChrW$(&H421) & _
                  ChrW$(&H42F)
End Sub

Public Sub InitialReadingLogConfig() 'Initial enable/disable logging
    If Dir(iniPath, vbNormal) = "" Then
        If RegValueExists("LogEnabled") Then
            LogEnabled = CBool(Val(RegReadSetting("LogEnabled", "0"))) 'Default is Disabled
        End If
    Else
        LogEnabled = CBool(Val(GetSetting("LogEnabled", "0"))) 'Default is Disabled
    End If
End Sub

Public Sub ReadMessageTrackingSettings()
    If Dir(iniPath, vbNormal) = "" Then
        If LogEnabled Then LogToFile "ReadMessageTrackingSettings: INI file not found. Try to load settings from registry."
        If RegValueExists("TrackingEnabled") Then
            If LogEnabled Then LogToFile "ReadMessageTrackingSettings: Registry value TrackingEnabled exists."
            READING_CAT = RegReadSetting("READING_CAT", "×ÈÒÀÅÒÑß")
            EDITING_CAT = RegReadSetting("EDITING_CAT", "ÐÅÄÀÊÒÈÐÓÅÒÑß")
            TrackingEnabled = CBool(Val(RegReadSetting("TrackingEnabled", "1")))
            RememberMsgsEnabled = CBool(Val(RegReadSetting("RememberMsgsEnabled", "1")))
            LogEnabled = CBool(Val(RegReadSetting("LogEnabled", "0")))
            DebugEnabled = CBool(Val(RegReadSetting("DebugEnabled", "0")))
            ForwardFirstOpenedAt = CBool(Val(RegReadSetting("ForwardFirstOpenedAt", "0")))
            ForwardOpenedAt = CBool(Val(RegReadSetting("ForwardOpenedAt", "0")))
            ForwardClosedAt = CBool(Val(RegReadSetting("ForwardClosedAt", "0")))
            EnableOpenedCategorization = CBool(Val(RegReadSetting("EnableOpenedCategorization", "1")))
            EnableProcessingInForeignMailbox = CBool(Val(RegReadSetting("EnableProcessingInForeignMailbox", "0")))
            DraftsTrackingEnabled = CBool(Val(RegReadSetting("DraftsTrackingEnabled", "0")))
            SavedDraftsTrackingEnabled = CBool(Val(RegReadSetting("SavedDraftsTrackingEnabled", "0")))
            maxLogSize = CLng(Val(RegReadSetting("maxLogSize", "2"))) 'Megabytes
            maxLogCount = CInt(Val(RegReadSetting("maxLogCount", "5"))) 'Count
            LogRotateCheckInterval = CInt(Val(RegReadSetting("LogRotateCheckInterval", "4"))) 'Hours
            SaveMessageTrackingSettingsToFile
        Else
            If LogEnabled Then
                LogToFile "ReadMessageTrackingSettings: Registry value TrackingEnabled NOT found. Saving defaults."
            End If
            SaveMessageTrackingSettings
        End If
    Else
        If LogEnabled Then LogToFile "ReadMessageTrackingSettings: " & iniPath
            READING_CAT = GetSetting("READING_CAT", "×ÈÒÀÅÒÑß")
            EDITING_CAT = GetSetting("EDITING_CAT", "ÐÅÄÀÊÒÈÐÓÅÒÑß")
            TrackingEnabled = CBool(Val(GetSetting("TrackingEnabled", "1")))
            RememberMsgsEnabled = CBool(Val(GetSetting("RememberMsgsEnabled", "1")))
            LogEnabled = CBool(Val(GetSetting("LogEnabled", "0")))
            DebugEnabled = CBool(Val(GetSetting("DebugEnabled", "0")))
            ForwardFirstOpenedAt = CBool(Val(GetSetting("ForwardFirstOpenedAt", "0")))
            ForwardOpenedAt = CBool(Val(GetSetting("ForwardOpenedAt", "0")))
            ForwardClosedAt = CBool(Val(GetSetting("ForwardClosedAt", "0")))
            EnableOpenedCategorization = CBool(Val(GetSetting("EnableOpenedCategorization", "1")))
            EnableProcessingInForeignMailbox = CBool(Val(GetSetting("EnableProcessingInForeignMailbox", "0")))
            DraftsTrackingEnabled = CBool(Val(GetSetting("DraftsTrackingEnabled", "0")))
            SavedDraftsTrackingEnabled = CBool(Val(GetSetting("SavedDraftsTrackingEnabled", "0")))
            maxLogSize = CLng(Val(GetSetting("maxLogSize", "2"))) 'Megabytes
            maxLogCount = CInt(Val(GetSetting("maxLogCount", "5"))) 'Count
            LogRotateCheckInterval = CInt(Val(GetSetting("LogRotateCheckInterval", "4"))) 'Hours
            SaveMessageTrackingSettingsToReg
    End If
    If LogEnabled Then LogToFile "ReadMessageTrackingSettings End"
End Sub

Public Sub SaveMessageTrackingSettings()
    
    SaveMessageTrackingSettingsToFile
    SaveMessageTrackingSettingsToReg
   
    If LogEnabled Then LogToFile "SaveMessageTrackingSettings End"
End Sub

Public Sub SaveMessageTrackingSettingsToFile()
    'File
        If LogEnabled Then LogToFile "SaveMessageTrackingSettings to file: " & iniPath
        SaveSetting "READING_CAT", READING_CAT
        SaveSetting "EDITING_CAT", EDITING_CAT
        SaveSetting "TrackingEnabled", CStr(Abs(CInt(TrackingEnabled)))
        SaveSetting "RememberMsgsEnabled", CStr(Abs(CInt(RememberMsgsEnabled)))
        SaveSetting "LogEnabled", CStr(Abs(CInt(LogEnabled)))
        SaveSetting "DebugEnabled", CStr(Abs(CInt(DebugEnabled)))
        SaveSetting "ForwardFirstOpenedAt", CStr(Abs(CInt(ForwardFirstOpenedAt)))
        SaveSetting "ForwardOpenedAt", CStr(Abs(CInt(ForwardOpenedAt)))
        SaveSetting "ForwardClosedAt", CStr(Abs(CInt(ForwardClosedAt)))
        SaveSetting "EnableOpenedCategorization", CStr(Abs(CInt(EnableOpenedCategorization)))
        SaveSetting "EnableProcessingInForeignMailbox", CStr(Abs(CInt(EnableProcessingInForeignMailbox)))
        SaveSetting "DraftsTrackingEnabled", CStr(Abs(CInt(DraftsTrackingEnabled)))
        SaveSetting "SavedDraftsTrackingEnabled", CStr(Abs(CInt(SavedDraftsTrackingEnabled)))
        SaveSetting "maxLogSize", CStr(Abs(CInt(maxLogSize)))
        SaveSetting "maxLogCount", CStr(Abs(CInt(maxLogCount)))
        SaveSetting "LogRotateCheckInterval", CStr(Abs(CInt(LogRotateCheckInterval)))
End Sub

Public Sub SaveMessageTrackingSettingsToReg()
    'Registry
        If LogEnabled Then LogToFile "SaveMessageTrackingSettings tor reg: " & REG_BASE
        RegWriteSetting "READING_CAT", READING_CAT
        RegWriteSetting "EDITING_CAT", EDITING_CAT
        RegWriteSetting "TrackingEnabled", CStr(Abs(CInt(TrackingEnabled)))
        RegWriteSetting "RememberMsgsEnabled", CStr(Abs(CInt(RememberMsgsEnabled)))
        RegWriteSetting "LogEnabled", CStr(Abs(CInt(LogEnabled)))
        RegWriteSetting "DebugEnabled", CStr(Abs(CInt(DebugEnabled)))
        RegWriteSetting "ForwardFirstOpenedAt", CStr(Abs(CInt(ForwardFirstOpenedAt)))
        RegWriteSetting "ForwardOpenedAt", CStr(Abs(CInt(ForwardOpenedAt)))
        RegWriteSetting "ForwardClosedAt", CStr(Abs(CInt(ForwardClosedAt)))
        RegWriteSetting "EnableOpenedCategorization", CStr(Abs(CInt(EnableOpenedCategorization)))
        RegWriteSetting "EnableProcessingInForeignMailbox", CStr(Abs(CInt(EnableProcessingInForeignMailbox)))
        RegWriteSetting "DraftsTrackingEnabled", CStr(Abs(CInt(DraftsTrackingEnabled)))
        RegWriteSetting "SavedDraftsTrackingEnabled", CStr(Abs(CInt(SavedDraftsTrackingEnabled)))
        RegWriteSetting "maxLogSize", CStr(Abs(CInt(maxLogSize)))
        RegWriteSetting "maxLogCount", CStr(Abs(CInt(maxLogCount)))
        RegWriteSetting "LogRotateCheckInterval", CStr(Abs(CInt(LogRotateCheckInterval)))
 End Sub


'=== MessagesTracking.ini READ/WRITE HELPERS ===
    Public Function GetSetting(ByVal key As String, ByVal value As String) As String
        Dim s As String * 255, l As Long
        l = GetPrivateProfileString("Settings", key, value, s, Len(s), iniPath)
        If LogEnabled Then LogToFile "GetSetting: " & key & " = " & Left$(s, l) & ", from: " & iniPath
        GetSetting = Left$(s, l)
    End Function

    Public Sub SaveSetting(ByVal key As String, ByVal value As String)
        If Dir(iniPath, vbNormal) = "" Then
            Dim inifile As Object, inits As Object
            Set inifile = CreateObject("Scripting.FileSystemObject")
            Set inits = inifile.CreateTextFile(iniPath, True, False) ' False -> ASCII (ANSI)
            inits.WriteLine "[Settings]"
            inits.Close
            If LogEnabled Then LogToFile "SaveSettings: Created ini file: " & iniPath
        End If
        Call WritePrivateProfileString("Settings", key, value, iniPath)
        If LogEnabled Then LogToFile "SaveSetting: " & key & " = " & value & ", to: " & iniPath
    End Sub
'=== MessagesTracking.ini READ/WRITE HELPERS ===

' Read string value with default fallback
Public Function RegReadSetting(ByVal key As String, Optional ByVal defaultValue As String = "") As String
    Dim ws As Object
    Set ws = CreateObject("WScript.Shell")
    On Error Resume Next
    RegReadSetting = ws.RegRead(REG_BASE & key)
    If Err.Number <> 0 Then
        RegReadSetting = defaultValue
        Err.Clear
    End If
    On Error GoTo 0
    If LogEnabled Then LogToFile "RegReadSetting: " & key & " = " & RegReadSetting
End Function

'=== Registry READ/WRITE HELPERS ===
' Write string value
Public Sub RegWriteSetting(ByVal key As String, ByVal value As String)
    Dim ws As Object
    Set ws = CreateObject("WScript.Shell")
    ws.RegWrite REG_BASE & key, value, "REG_SZ"
    If LogEnabled Then LogToFile "RegWriteSetting: " & key & " = " & value
End Sub

' Check string value
Public Function RegValueExists(ByVal valueName As String) As Boolean
    Dim ws As Object
    Set ws = CreateObject("WScript.Shell")
    On Error Resume Next
    Dim dummy As Variant
    dummy = ws.RegRead(REG_BASE & valueName)
    RegValueExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function
'=== Registry READ/WRITE HELPERS ===

'=== Check/Add/Remove CATEGORIES ===
Public Function HasCategory(ByVal mail As Outlook.mailItem, catName As String) As Boolean
   HasCategory = InStr(1, mail.Categories, catName, vbTextCompare) > 0
End Function

Public Sub AddCategory(ByVal mail As Outlook.mailItem, catName As String)
    Dim parts() As String, outCats As String, i As Long
    On Error Resume Next
        'If InStr(1, mail.Categories, catName, vbTextCompare) = 0 Then
        If Not HasCategory(mail, catName) Then
            'If LogEnabled Then LogToFile "AddCategory: Add CAT: " & catName
            If Len(Trim$(mail.Categories)) > 0 Then
                mail.Categories = mail.Categories & "; " & catName
            Else
                mail.Categories = catName
            End If
            'If catName = EDITING_CAT Then mail.Save
            If LogEnabled Then If Err.Number = 0 Then LogToFile "AddCategory: Added CAT: " & catName
        Else
            'If LogEnabled Then LogToFile "AddCategory: Already exist CAT: " & catName
        End If
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "AddCategory: ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
    On Error GoTo 0
    'If LogEnabled Then LogToFile "AddCategory: Summary CAT's: " & mail.Categories
End Sub


Public Sub RemoveCategory(ByVal mail As Outlook.mailItem, catName As String)
    Dim parts() As String, outCats As String, i As Long
    On Error Resume Next
        'If InStr(1, mail.Categories, catName, vbTextCompare) > 0 Then
        If HasCategory(mail, catName) Then
            'If LogEnabled Then LogToFile "RemoveCategory: Remove CAT: " & catName
            parts = Split(mail.Categories, ";")
            outCats = ""
            For i = LBound(parts) To UBound(parts)
                If StrComp(Trim$(parts(i)), catName, vbTextCompare) <> 0 Then
                    If Len(outCats) > 0 Then outCats = outCats & "; "
                    outCats = outCats & Trim$(parts(i))
                End If
            Next
            mail.Categories = outCats
            'If catName = EDITING_CAT Then mail.Save
            If LogEnabled Then If Err.Number = 0 Then LogToFile "RemoveCategory: Removed CAT: " & catName
        Else
            'If LogEnabled Then LogToFile "RemoveCategory: Not exist CAT: " & catName
        End If
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "RemoveCategory: ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
    On Error GoTo 0
    'If LogEnabled Then LogToFile "RemoveCategory: Summary CAT's: " & mail.Categories
End Sub
'=== Check/Add/Remove CATEGORIES ===

'=== Remembering opened messages subsystem ===
    ' Add EntryID to dat file if not exists
    Public Sub AddOpenedMessageToDat(eid As String)
        
        'Do not add auto-opened messages to DAT
        If mIsAutoOpened Then Exit Sub
        
        Dim f As Integer
        Dim line As String
        Dim exists As Boolean
        
        If Len(Trim$(eid)) = 0 Then Exit Sub
        If LogEnabled Then LogToFile "AddOpenedMessageToDat: entryID: " & eid
        
        On Error Resume Next
        ' Check for duplicate if file exists
        If Dir(datPath, vbNormal) <> "" Then
            f = FreeFile
            Open datPath For Input As #f
            Do While Not EOF(f)
                Line Input #f, line
                If StrComp(line, eid, vbTextCompare) = 0 Then
                    exists = True
                    Exit Do
                End If
            Loop
            Close #f
        End If
        ' Append EntryID if not exists (creates file if missing)
        If Not exists Then
            f = FreeFile
            Open datPath For Append As #f
            Print #f, eid
            Close #f
        Else
            If LogEnabled Then LogToFile "AddOpenedMessageToDat: Skip becouse already exists: entryID: " & eid
        End If
        On Error GoTo 0

        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "AddOpenedMessageToDat: Error: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If

    End Sub

    ' Remove EntryID from dat file if exists
    Public Sub RemoveOpenedMessageFromDat(eid As String)
        
        Dim f As Integer
        Dim line As String
        Dim lines As Collection
        Dim i As Long
        
        If Len(Trim$(eid)) = 0 Then Exit Sub
        If LogEnabled Then LogToFile "RemoveOpenedMessageFromDat: entryID: " & eid
        Set lines = New Collection
        
        On Error Resume Next
        ' Read all lines except the one to remove
        If Dir(datPath, vbNormal) <> "" Then
            f = FreeFile
            Open datPath For Input As #f
            Do While Not EOF(f)
                Line Input #f, line
                If StrComp(line, eid, vbTextCompare) <> 0 Then
                    lines.Add line
                Else
                    If LogEnabled Then LogToFile "RemoveOpenedMessageFromDat: Removing entryID: " & eid
                End If
            Loop
            Close #f
        End If
        ' Rewrite file without removed EntryID
        f = FreeFile
        Open datPath For Output As #f
        For i = 1 To lines.Count
            Print #f, lines(i)
        Next
        Close #f
        On Error GoTo 0

        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "RemoveOpenedMessageFromDat: Error: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If

    End Sub

    Public Sub SaveEntryIdToTmp(entryId As String)
        On Error Resume Next
        Dim f As Integer
        f = FreeFile
        Open eidtmpPath For Output As #f
        Print #f, entryId
        Close #f
        On Error GoTo 0
    End Sub

    Public Sub ReadEntryIdFromTmp()
        On Error Resume Next
        mEntryIdNotOpened = ""
        If Dir(eidtmpPath) = "" Then Exit Sub
        Dim f As Integer
        f = FreeFile
        Open eidtmpPath For Input As #f
        Line Input #f, mEntryIdNotOpened
        Close #f
        On Error GoTo 0
        If mEntryIdNotOpened = "" Then
            DeleteEntryIdTmp
            Exit Sub
        End If
        GetSubjAndDateByEntryId mEntryIdNotOpened
        If mEntryIdNotOpenedDate = "" Then
            DeleteEntryIdTmp
            Exit Sub
        End If
        'If LogEnabled Then
            LogToFile "ReadEntryIdFromTmp: EntryID of the message that failed to open last time: " & mEntryIdNotOpened
            LogToFile "ReadEntryIdFromTmp: Failed message date: " & mEntryIdNotOpenedDate & ", Subj: " & mEntryIdNotOpenedSubj
        'End If
    End Sub
    
    Public Function HasFailedEntryIdInTmp(entryId As String) As Boolean
        HasFailedEntryIdInTmp = False
        If Trim(mEntryIdNotOpened) = "" Then Exit Function
        If mEntryIdNotOpened = entryId Then
            HasFailedEntryIdInTmp = True
        End If
    End Function
    
    Public Sub DeleteEntryIdTmp()
        On Error Resume Next
        If Dir(eidtmpPath) <> "" Then Kill eidtmpPath
        On Error GoTo 0
    End Sub

    Public Sub GetSubjAndDateByEntryId(ByVal entryId As String)
        On Error GoTo ErrHandler
        
        Dim ns As Outlook.NameSpace
        Dim itm As Object ' MailItem or other
        
        Set ns = Application.GetNamespace("MAPI")
        Set itm = ns.GetItemFromID(entryId)
        
        If Not itm Is Nothing Then
            'Subject
            mEntryIdNotOpenedSubj = itm.Subject
            
            'ReceivedTime or SentOn
            If TypeName(itm) = "MailItem" Then
                If itm.ReceivedTime <> #1/1/4501# Then
                    mEntryIdNotOpenedDate = Format(itm.ReceivedTime, "dd.mm.yyyy HH:nn:ss")
                Else
                    mEntryIdNotOpenedDate = Format(itm.SentOn, "dd.mm.yyyy HH:nn:ss")
                End If
            Else
                mEntryIdNotOpenedDate = ""
            End If
        Else
            mEntryIdNotOpenedSubj = ""
            mEntryIdNotOpenedDate = ""
        End If
    
        Exit Sub
    
ErrHandler:
        mEntryIdNotOpenedSubj = ""
        mEntryIdNotOpenedDate = ""
        On Error GoTo 0
    End Sub

'=== Remembering opened messages subsystem ===

Public Function GetConversationRoot(mailItem As Outlook.mailItem) As String
    If mailItem.ConversationIndex <> "" Then
        ' 44 symbols (22 bytes)
        GetConversationRoot = Left$(mailItem.ConversationIndex, 44)
    Else
        GetConversationRoot = ""
    End If
End Function

Public Function GetInternetID(mi As Outlook.mailItem) As String
    On Error Resume Next
    GetInternetID = mi.PropertyAccessor.GetProperty(PR_INTERNET_MESSAGE_ID)
End Function

'Checking MailBox
Public Function IsMyMailbox(mail As Outlook.mailItem) As Boolean
    Dim mailStore As Outlook.store 'mailStore.DisplayName
    Dim mailParent As Outlook.MAPIFolder
    Dim storeType As OlExchangeStoreType

    If LogEnabled Then LogToFile "IsMyMailbox: Checking the target mailbox: mIsAutoOpened=" & mIsAutoOpened
    
    'On Error GoTo errHandler
    On Error Resume Next

    If mail Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mail is empty. Terminate all checks."
        GoTo ErrHandler
    End If
    
    Set mailParent = mail.Parent
    If mailParent Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mailParent:mail.Parent is empty. Terminate all checks."
        GoTo ErrHandler
    End If
    
    Set mailStore = mailParent.store
    If mailStore Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mailStore:mailParent.store is empty. Terminate all checks."
        GoTo ErrHandler
    End If

    If mMyStore.StoreID = "" Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mMyStore.StoreID is empty. Terminate all checks."
        GoTo ErrHandler
    End If
    
    'EXAMPLES
        'olExchangeMailbox = 0 'Exchange
        'olExchangePublicFolder = 1 'Exchange public
        'olNotExchange = 2 ' PST/OST
        'olOther = 3 'Unknown
        'Store type
        'Select Case mailStore.ExchangeStoreType
        '    Case 0  ' olExchangeMailbox
        '        storeType = "Exchange Mailbox"
        '    Case 1  ' olExchangePublicFolder
        '        storeType = "Exchange Public Folder"
        '    Case 2  ' olNotExchange
        '        storeType = "PST/OST"
        '    Case Else
        '        storeType = "Unknown"
        'End Select
    'EXAMPLES
    
    storeType = mailStore.ExchangeStoreType
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "IsMyMailbox: current storeType:mailStore.ExchangeStoreType is empty. Unknown mailbox. Terminate all checks."
        IsMyMailbox = False
        GoTo ErrHandler
    End If
    
    On Error GoTo ErrHandler
    ' Compare store IDs directly (safe for Outlook 2010)
    If mailStore.StoreID = mMyStore.StoreID Then
        If LogEnabled Then LogToFile "IsMyMailbox: This is my Exchange mailbox: [mMyStore.StoreID]: " & mailStore.DisplayName
        IsMyMailbox = True
    ElseIf storeType = olExchangeMailbox Then
        If LogEnabled Then LogToFile "IsMyMailbox: This is not my Exchange mailbox: [olExchangeMailbox]: " & mailStore.DisplayName
        IsMyMailbox = False
    Else
        ' Local PST/OST is considered my own
        If LogEnabled Then LogToFile "IsMyMailbox: This is local store [PST/OST]: " & mailStore.DisplayName
        IsMyMailbox = True
    End If
    
    If Err.Number <> 0 Then
        GoTo ErrHandler
    End If
    
    Exit Function
    
ErrHandler:
    If LogEnabled Then
        LogToFile "IsMyMailbox: ERROR: " & Err.Number & " - " & Err.Description
    End If
    Err.Clear
    On Error GoTo 0

End Function




