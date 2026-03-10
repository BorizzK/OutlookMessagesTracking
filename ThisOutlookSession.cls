'====================
' ThisOutlookSession
'====================

Option Explicit

'Version
'Public Const omtsVersion As String = "x.xx.xx.xx.xxxx.xxxx" 'CurrentVersion.Build.Date[dd.mm.yyyy].Time 'Example
'Public Const omtsName As String = "Outlook Messages Tracking system version "
'Public Const omtsAuthor As String = "(C) 2025 by Borizz.K [borizz.k@gmail.com]"
'Public mApplicationHeaderString As String 'omtsName & " " & omtsVersion & ", " & omtsAuthor
'Version

'Globally definded in Module: Globals:
'Public READING_CAT As String
'Public EDITING_CAT As String
'Public TrackingEnabled As Boolean
'Public RememberMsgsEnabled As Boolean
'Public LogEnabled As Boolean
'Public DebugEnabled As Boolean
'Public ForwardOpenedAt As Boolean
'Public ForwardFirstOpenedAt As Boolean
'Public ForwardClosedAt As Boolean
'Public EnableOpenedCategorization As Boolean
'Public EnableProcessingInForeignMailbox As Boolean
'Public DraftsTrackingEnabled As Boolean
'Public SavedDraftsTrackingEnabled As Boolean
' --- Parameters for rotation ---
'Public maxLogSize As Long ' = 1 ' 1 MB for example 'Defined in Globals 'Set in Application_Startup / Settings form
'Public maxLogCount As Integer ' = 10 ' Number of rotated files to keep 'Defined in Globals 'Set in Application Startup / Settings form
'Public LogRotateCheckInterval As Integer ' = 4 ' Hours ' Defined in Globals 'Set in Application_Startup and Settings file / Settings form

'Public InspectorHandlers As Collection 'Defined in Globals
'Public mMyStore As Outlook.store 'Current Outlook Store 'Defined in Globals

'Public mWaitBeforeROM As Long
'Public mWaitBeforeOmWarnClosed As Long
'Public mIsAutoOpened As Boolean
'Public mIsAutoOpenedSuccess As Boolean
'Public mOpenMessageNumber As Integer 'Open Message sequence number
'Public mOpenedMessagesCount As Integer 'Successfully Opened Message sequence number
'Public mSkippedMessagesCount As Integer 'Skipped Message sequence number
'Public mFailedMessagesCount As Integer 'Failed Message sequence number

'Public mShow_omWarning As Boolean 'Show / Not Show MsgBox at Startup 'Globals

Dim WithEvents mInspectors As Outlook.Inspectors
Private WithEvents DraftsItems As Outlook.Items
Private mRestoreQueue As Collection 'Remembering opened messages subsystem

Private Sub Application_Startup()

    Application.Session.SendAndReceive False
    
    If IzExWDtX() Then
        'SeMaphore
        MsgBox "Outlook Messages Tracking System Is Expired.", vbCritical
        'Exit Sub
    End If

    Dim cat As Outlook.Category
    mWaitBeforeROM = 3 'Seconds to wait before restore opened messages
    mWaitBeforeOmWarnClosed = mWaitBeforeROM
    mIsAutoOpened = False 'Signal about Autoopen messages
    mIsAutoOpenedSuccess = False 'Signal about Autoopen messages is complete
    mOpenMessageNumber = 0
    mOpenedMessagesCount = 0
    mSkippedMessagesCount = 0
    mFailedMessagesCount = 0
    mShow_omWarning = True 'Globals 'Need add to config
    
    LoadDefaultSettings 'Globals

    InitialReadingLogConfig 'Globals

    'If LogEnabled Then
        LogToFile mApplicationHeaderString 'Defined in Globals
        LogToFile "Application_Startup(): Initializing."
    'End If

    LogCheckAndRotateTest 'Logging

    ReadMessageTrackingSettings
    
    If LogEnabled Then
        LogToFile "Application_Startup(): TrackingEnabled: " & TrackingEnabled
        LogToFile "Application_Startup(): RememberMsgsEnabled: " & RememberMsgsEnabled
        LogToFile "Application_Startup(): LogEnabled: " & LogEnabled
        LogToFile "Application_Startup(): DebugEnabled: " & DebugEnabled
        LogToFile "Application_Startup(): ForwardOpenedAt: " & ForwardOpenedAt
        LogToFile "Application_Startup(): ForwardFirstOpenedAt: " & ForwardFirstOpenedAt
        LogToFile "Application_Startup(): ForwardClosedAt: " & ForwardClosedAt
        LogToFile "Application_Startup(): EnableOpenedCategorization: " & EnableOpenedCategorization
        LogToFile "Application_Startup(): EnableProcessingInForeignMailbox: " & EnableProcessingInForeignMailbox
        LogToFile "Application_Startup(): DraftsTrackingEnabled: " & DraftsTrackingEnabled
        LogToFile "Application_Startup(): SavedDraftsTrackingEnabled: " & SavedDraftsTrackingEnabled
        LogToFile "Application_Startup(): maxLogSize: " & maxLogSize
        LogToFile "Application_Startup(): maxLogCount: " & maxLogCount
        LogToFile "Application_Startup(): LogRotateCheckInterval: " & LogRotateCheckInterval
    End If

    'Button - call AddSettingsButtonExplorer from frmSettinsCode
        On Error Resume Next
        AddSettingsButtonExplorer
        On Error GoTo 0
    'Button

    'SESSION HOOK
     mWmEndSession = False
    'SessionHook_Initialize
    'SessionHook_Log "Outlook started"
    'SESSION HOOK

    ' Ensure categories exist
    On Error Resume Next
    Set cat = Application.Session.Categories(READING_CAT)
    If cat Is Nothing Then Application.Session.Categories.Add READING_CAT, 17 'Dark Orange
    Set cat = Application.Session.Categories(EDITING_CAT)
    If cat Is Nothing Then Application.Session.Categories.Add EDITING_CAT, 17 'Dark Orange
    On Error GoTo 0

    ' Initialize inspectors collection
    Set mInspectors = Application.Inspectors
    Set InspectorHandlers = New Collection

    ' Drafts folder
    Set DraftsItems = Session.GetDefaultFolder(olFolderDrafts).Items

    'ShowTrackingStatus 'Status bar
    'SetupTrackingColumns 'Tracking columns settings
    
    Set mMyStore = Application.Session.GetDefaultFolder(olFolderInbox).store 'mMyStore defined in Globals
    If LogEnabled Then LogToFile "Application_Startup(): Current mailbox: " & Application.Session.CurrentUser.Address & ", StoreID: " & mMyStore.StoreID
    
    'Remembering opened messages subsystem
    If RememberMsgsEnabled Then
        If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Initializing."
        Dim cmdLine As String
        cmdLine = Command$
        If InStr(1, cmdLine, "/restore", vbTextCompare) = 0 Then
            ' No Restore option '/restore'
            Application.Session.SendAndReceive False '
            RestoreOpenedMessages
            If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Initialized."
        Else
            If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Restore option difined. Initialized."
        End If
    Else
        If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Disabled."
    End If

    'If LogEnabled Then
        LogToFile "Application_Startup(): Initialized."
    'End If

    ' Application.Session.SendAndReceive True
    
     ApplyCorporateView 'Apply Corporate View for Outlook 2016 for one time

End Sub

Private Sub Application_Quit()
    SessionHook_Log "Outlook terminating"
    SessionHook_Terminate
End Sub

Sub ApplyCorporateView()
    Dim folder As Outlook.folder
    Dim view As Outlook.view
    'Dim cv As Outlook.ConditionalFormat
    Dim cv As Object
    Dim viewName As String
    
    viewName = "CorporateView"

    ' --- Ïðîâåðêà âåðñèè Outlook ---
    Dim ver As String
    ver = Application.Version ' Íàïðèìåð, "16.0.5360.1000"
    If Left(ver, 2) <> "16" Then Exit Sub

    ' --- Ïðîõîäèì ïî âñåì Mail ïàïêàì ---
    For Each folder In Application.Session.Folders
        On Error Resume Next
        If folder.DefaultItemType <> olMailItem Then GoTo NextFolder
        
        ' --- Ïðîâåðÿåì, âûïîëíåíî ëè óæå ---
        Set view = Nothing
        Set view = folder.Views(viewName)
        If Not view Is Nothing Then GoTo NextFolder ' Óæå ñîçäàíî > ïðîïóñêàåì
        
        ' --- Ñîçäàåì TableView ---
        Set view = folder.Views.Add(viewName, olTableView, olViewSaveOptionThisFolderEveryone)
        
        ' Íàñòðîéêà View
        With view
            .ShowPreview = False
            .Apply
            .Save
        End With
        
        ' Reading Pane âíèçó
        On Error Resume Next
        Application.ActiveExplorer.Activate
        Application.ActiveExplorer.CurrentFolder = folder
        Application.ActiveExplorer.CommandBars.ExecuteMso "ReadingPaneBottom"
        On Error GoTo 0
        
        ' --- Conditional Formatting ---
        ' Äîáàâëÿåì íîâîå ïðàâèëî "CorporateText"
        Dim ruleName As String
        ruleName = "CorporateText"
        
        ' Óäàëÿåì ñòàðîå ïðàâèëî ñ òàêèì èìåíåì, åñëè åñòü
        For Each cv In view.ConditionalFormatting
            If cv.Name = ruleName Then cv.Delete
        Next cv
        
        Set cv = view.ConditionalFormatting.Add(ruleName)
        With cv.Font
            .Color = RGB(0, 0, 0)   ' ×åðíûé òåêñò
            .Bold = False            ' Ïî óìîë÷àíèþ
        End With
        cv.Condition = ""            ' Ïðèìåíÿåòñÿ êî âñåì ïèñüìàì
        view.Apply
        view.Save
        
NextFolder:
    Next folder
End Sub


' --- New Inspector opened ---
Private Sub mInspectors_NewInspector(ByVal Inspector As Outlook.Inspector)
    
    If TypeOf Inspector.CurrentItem Is Outlook.mailItem Then
    
        'Init variables
            'Dim prop As Outlook.UserProperty
            'Dim parts() As String, outCats As String, i As Long
            Dim mail As Outlook.mailItem
            Set mail = Inspector.CurrentItem
            If mail Is Nothing Then Exit Sub
            Dim entryId As String
            entryId = mail.entryId
            'Inspector Handlers
            Dim NewRomInspectorHandler As romInspectorHandler 'Remeber Opened Messages (Rom) and Categorization (optional)
            Dim NewTrackInspectorHandler As trackInspectorHandler 'Tracking
            Dim InspectorKey As String
        'Init variables
       
        'Begin
            If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector:"
            CleanupEmptyDrafts mail 'Cleanup empy Drafts 'mail is exclude 'Must be moved to Globals
        'Begin

        'Check mailbox
            'If Not EnableProcessingInForeignMailbox Then
            '    If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Checking Mailbox."
            '    If IsMyMailbox(mail) Then
            '        If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Own Mailbox."
            '    Else
            '        If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Foreign Mailbox: Skip."
            '        Exit Sub
            '    End If
            'End If
        'Check mailbox

        '#1
        If mail.Sent = True Then 'Regular sended/recivied message
            
            If TrackingEnabled Then 'Tracking Enabled
                ' --- Track inspector with TrackInspectorHandler class ---
                If LogEnabled Then LogToFile "NewInspector: Messages Tracking Enabled:"
                Set NewTrackInspectorHandler = InitializeNewTrackInspector(Inspector, "Msg")
                InspectorKey = NewTrackInspectorHandler.InspectorKey
                If LogEnabled Then
                    LogToFile "NewInspector: Open Saved message: Key: " & InspectorKey & ", entryID: " & mail.entryId
                    If Len(Trim$(mail.Subject)) <> 0 Then
                        LogToFile "NewInspector: Open Saved Message: Key: " & InspectorKey & ", Subj: " & mail.Subject
                    End If
                End If
            Else 'Tracking Disabled 'Disable Tracking, Enable Remeber Opened Messages (Rom)
                If RememberMsgsEnabled Then
                    ' --- Not Track inspector with RomInspectorHandler class ---
                    If LogEnabled Then LogToFile "NewInspector: Messages Tracking Disabled, Rom enabled."
                    Set NewRomInspectorHandler = InitializeNewRomInspector(Inspector, "Msg")
                    InspectorKey = NewRomInspectorHandler.InspectorKey
                    If LogEnabled Then
                        LogToFile "NewRomInspector: Open Saved message: Key: " & InspectorKey & ", entryID: " & mail.entryId
                        If Len(Trim$(mail.Subject)) <> 0 Then
                            LogToFile "NewRomInspector: Open Saved Message: Key: " & InspectorKey & ", Subj: " & mail.Subject
                        End If
                    End If
                Else
                    If LogEnabled Then LogToFile "NewInspector: Messages Tracking Disabled: Terminating."
                    Exit Sub
                End If
            End If
        
        '#2
        Else 'Drafts new/reply/forward Draft
        
           Dim draftsTrack As Boolean
           draftsTrack = False

           If entryId = "" Then 'New empty/reply/forward not saved Draft
                
                If TrackingEnabled Then 'Tracking Enabled
                    If DraftsTrackingEnabled Then 'Drafts Tracking Enabled
                        draftsTrack = True
                    End If
                End If
                
                If draftsTrack Then 'Drafts Tracking Enabled
                    ' --- Track inspector with TrackInspectorHandler class ---
                    If LogEnabled Then LogToFile "NewInspector: New Drafts TrackingEnabled:"
                    Set NewTrackInspectorHandler = InitializeNewTrackInspector(Inspector, "Draft")
                    InspectorKey = NewTrackInspectorHandler.InspectorKey
                Else 'Drafts Tracking Disabled 'Disable Tracking, Enable Remeber Opened Messages (Rom)
                    If RememberMsgsEnabled Then
                        ' --- Not Track inspector with RomInspectorHandler class ---
                        If LogEnabled Then LogToFile "NewInspector: New Drafts Tracking Disabled, Rom enabled."
                        Set NewRomInspectorHandler = InitializeNewRomInspector(Inspector, "Draft")
                        InspectorKey = NewRomInspectorHandler.InspectorKey
                    Else
                        If LogEnabled Then LogToFile "NewInspector: New Drafts Tracking Disabled: Terminating."
                        Exit Sub
                    End If
                End If

                If LogEnabled Then
                    LogToFile "NewInspector: Open New Draft Message: Key: " & InspectorKey
                   'If Len(Trim$(mail.Subject)) = 0 And Len(mail.Body) < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                    If Len(Trim$(mail.Subject)) = 0 And mail.Size < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                        LogToFile "NewInspector: Open New Clear Draft Message:"
                    Else
                        If Len(Trim$(mail.Subject)) <> 0 Then
                            LogToFile "NewInspector: Open New Draft Message: " & InspectorKey & ", Subj: " & mail.Subject
                        End If
                    End If
                End If
             
            Else 'Saved Draft

                If TrackingEnabled Then 'Tracking Enabled
                    If SavedDraftsTrackingEnabled Then 'Saved Drafts Tracking Enabled
                        draftsTrack = True
                    End If
                End If
                
                If draftsTrack Then 'Drafts Tracking Enabled
                    ' --- Track inspector with TrackInspectorHandler class ---
                    If LogEnabled Then LogToFile "NewInspector: Saved Drafts TrackingEnabled:"
                    Set NewTrackInspectorHandler = InitializeNewTrackInspector(Inspector, "Saved Draft")
                    InspectorKey = NewTrackInspectorHandler.InspectorKey
                Else 'Drafts Tracking Disabled 'Disable Tracking, Enable Remeber Opened Messages (Rom)
                    If RememberMsgsEnabled Then
                        ' --- Not Track inspector with RomInspectorHandler class ---
                        If LogEnabled Then LogToFile "NewInspector: Saved Drafts Tracking Disabled, Rom enabled."
                        Set NewRomInspectorHandler = InitializeNewRomInspector(Inspector, "Saved Draft")
                        InspectorKey = NewRomInspectorHandler.InspectorKey
                    Else
                        If LogEnabled Then LogToFile "NewInspector: Saved Drafts Tracking Disabled: Terminating."
                        Exit Sub
                    End If
                End If
                
                If LogEnabled Then
                    LogToFile "NewInspector: Open Saved Draft message: Key: " & InspectorKey & ", entryID: " & mail.entryId
                    If Len(Trim$(mail.Subject)) <> 0 Then
                        LogToFile "NewInspector: Open Saved Draft Message: Key: " & InspectorKey & ", Subj: " & mail.Subject
                    End If
                End If

            End If
        
        End If

        If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: End. Opened Inspectors summary: " & InspectorHandlers.Count

    End If

End Sub

Private Function InitializeNewRomInspector(ByVal Inspector As Outlook.Inspector, inspType As String) As romInspectorHandler
    If LogEnabled Then LogToFile "NewInspector: InitializeNewRomInspector: Initialize new RomInspectorHandler:"
    Dim NewRomInspectorHandler As romInspectorHandler
    Set NewRomInspectorHandler = New romInspectorHandler
    NewRomInspectorHandler.Init Inspector, inspType 'Sub Init in RomInspectorHandler class
    InspectorHandlers.Add NewRomInspectorHandler, NewRomInspectorHandler.InspectorKey 'InspectorHandlers Declared in module Globals, Removing in DestroyClass() in Class module: RomInspectorHandler: [Outlook calls Class_Terminate()]
    Set InitializeNewRomInspector = NewRomInspectorHandler
End Function

Private Function InitializeNewTrackInspector(ByVal Inspector As Outlook.Inspector, inspType As String) As trackInspectorHandler
    If LogEnabled Then LogToFile "NewInspector: InitializeNewTrackInspector Initialize new TrackInspectorHandler:"
    Dim NewTrackInspectorHandler As trackInspectorHandler
    Set NewTrackInspectorHandler = New trackInspectorHandler
    NewTrackInspectorHandler.Init Inspector, inspType 'Sub Init in TrackInspectorHandler class
    If LogEnabled Then LogToFile "NewInspector: Initialize new TrackInspectorHandler: Key: " & NewTrackInspectorHandler.InspectorKey
    InspectorHandlers.Add NewTrackInspectorHandler, NewTrackInspectorHandler.InspectorKey 'InspectorHandlers Declared in module Globals, Removing in DestroyClass() in Class module: TrackInspectorHandler: [Outlook calls Class_Terminate()]
    Set InitializeNewTrackInspector = NewTrackInspectorHandler
End Function

' --- ItemSend: remove tracking fields for drafts / replies / forwards ---
Private Sub Application_ItemSend(ByVal Item As Object, Cancel As Boolean)
    
    '
    ' Set mIsSended to True in target InspectorHandler !!!
    '
    
    If Item.Class = olMail Then

        Dim entryId As String
        Dim entryIDStr As String
        Dim TrackingTag As String
        Dim TrackingTagStr As String
        Dim prop As Outlook.UserProperty
        On Error Resume Next
        'Set prop = Item.UserProperties.Find("TrackingTag")
        entryId = Item.entryId
        On Error GoTo 0
        
        'If Not prop Is Nothing Then
        '    TrackingTag = prop.value
        '    prop.Delete 'Delete Tracking Tag from message
        '    Set prop = Nothing
        'End If
        
        'TrackingTagStr = TrackingTag
        'If TrackingTagStr = "" Then
        '    TrackingTagStr = "unknown"
        'End If
        
        entryIDStr = entryId
        If entryIDStr = "" Then
            entryIDStr = "unknown"
        End If

        If LogEnabled Then LogToFile "Application_ItemSend: Start Processing: entryID: " & entryIDStr
        'If LogEnabled Then LogToFile "Application_ItemSend: Processing: TrackingTag: " & TrackingTagStr

        ' Remove custom fields from outgoing message
            Set prop = Item.UserProperties.Find("FirstOpenedAt")
            If Not prop Is Nothing Then
                prop.Delete
                Set prop = Nothing
                If LogEnabled Then LogToFile "Application_ItemSend: cleared PROP: FirstOpenedAt: " & Item.Subject
            End If
    
            Set prop = Item.UserProperties.Find("OpenedAt")
            If Not prop Is Nothing Then
                prop.Delete
                Set prop = Nothing
                If LogEnabled Then LogToFile "Application_ItemSend: cleared PROP: OpenedAt: " & Item.Subject
            End If
    
            Set prop = Item.UserProperties.Find("ClosedAt")
            If Not prop Is Nothing Then
                prop.Delete
                Set prop = Nothing
                If LogEnabled Then LogToFile "Application_ItemSend: cleared PROP: ClosedAt: " & Item.Subject
            End If
        ' Remove custom fields from outgoing message

        ' Clean custom categories from outgoing message
            If LogEnabled Then LogToFile "Application_ItemSend: RemoveCategory Item, READING_CAT"
            RemoveCategory Item, READING_CAT 'HasCategory and RemoveCategory defined in Globals
            If LogEnabled Then LogToFile "Application_ItemSend: RemoveCategory Item, EDITING_CAT"
            RemoveCategory Item, EDITING_CAT 'HasCategory and RemoveCategory defined in Globals
        ' Clean custom categories from outgoing message

        ' Save with error logging
            On Error Resume Next
            Item.Save
            If Err.Number <> 0 Then
                If LogEnabled Then LogToFile "Application_ItemSend: ERROR saving mail: " & Item.Subject & " - " & Err.Number & " - " & Err.Description
                Err.Clear
            End If
            On Error GoTo 0
        ' Save with error logging

        ' Logging
            Dim mItemSendLogEnabled As Boolean
            mItemSendLogEnabled = False '=LogEnabled
            If mItemSendLogEnabled Then
                Dim rec As Outlook.Recipient
                Dim toList As String, ccList As String, bccList As String
                Dim smtpAddress As String
            
                ' We go through all recipients and form correct lists
                For Each rec In Item.Recipients
                    On Error Resume Next
                    Select Case rec.Type
                        Case olTo
                            smtpAddress = GetSMTPAddress(rec)
                            toList = toList & smtpAddress & "; "
                        Case olCC
                            smtpAddress = GetSMTPAddress(rec)
                            ccList = ccList & smtpAddress & "; "
                        Case olBCC
                            smtpAddress = GetSMTPAddress(rec)
                            bccList = bccList & smtpAddress & "; "
                    End Select
                    On Error GoTo 0
                Next
            
                ' Check empty lists
                If Len(toList) = 0 Then toList = "(none)"
                If Len(ccList) = 0 Then ccList = "(none)"
                If Len(bccList) = 0 Then bccList = "(none)"
            
                ' Ger sender address
                Dim senderAddress As String
                If Not Item.SendUsingAccount Is Nothing Then
                    senderAddress = Item.SendUsingAccount.smtpAddress
                Else
                    senderAddress = "(unknown)"
                End If
            
                LogToFile "Application_ItemSend: From: " & senderAddress & _
                          ", To: " & toList & _
                          ", CC: " & ccList & _
                          ", BCC: " & bccList & _
                          ", Subject: " & Item.Subject
            End If
        ' Logging

        If entryId = "" Then
            entryIDStr = Item.entryId
            If entryIDStr = "" Then
                entryIDStr = "unknown"
            End If
        End If

        ' Sended marking - example
        '    On Error Resume Next
        '    If TrackingTag <> "" Then
        '        Dim h As Object
        '        On Error Resume Next
        '        Set h = InspectorHandlers(TrackingTag)
        '        On Error GoTo 0
        '        If Not h Is Nothing Then
        '            h.MarkAsSended 'Set mIsSended in InspectorHandler
        '        End If
        '    End If
        '    On Error GoTo 0
        ' Sended marking

        ' Sended marking
            Dim handler As Object
            On Error Resume Next
            For Each handler In InspectorHandlers
                If Not handler Is Nothing Then
                    If handler.mail Is Item Then
                        If LogEnabled Then LogToFile "Application_ItemSend: Inspector discovered: Key: " & handler.InspectorKey
                        handler.MarkAsSended 'Set mIsSended in InspectorHandler
                        Exit For
                    End If
                End If
            Next
            On Error GoTo 0
        ' Sended marking
        
        If LogEnabled Then LogToFile "Application_ItemSend: Finish Processing: " & entryIDStr
    
    End If
    
End Sub

'Public Function IsMyMailbox(mail As Outlook.mailItem) As Boolean 'Moved to Globals

'=== Get SMTP adreess Helper ===
Private Function GetSMTPAddress(rec As Outlook.Recipient) As String
    On Error Resume Next
    Dim addr As String
    Dim exchUser As Outlook.ExchangeUser

    ' Exchage or not Exchange, that is the question :-)
    If rec.AddressEntry.AddressEntryUserType = olExchangeUserAddressEntry Or _
       rec.AddressEntry.AddressEntryUserType = olExchangeRemoteUserAddressEntry Then
        Set exchUser = rec.AddressEntry.GetExchangeUser
        If Not exchUser Is Nothing Then
            addr = exchUser.PrimarySmtpAddress
        Else
            addr = rec.Address
        End If
    Else
        addr = rec.Address
    End If
    
    GetSMTPAddress = addr
End Function

'Under Construction
' === Drafts processing ===

'Set DraftsItems = Session.GetDefaultFolder(olFolderDrafts).Items

Private Sub DraftsItems_ItemAdd(ByVal Item As Object)

    If TypeOf Item Is Outlook.mailItem Then

        On Error Resume Next
        
        DoEvents

        If Not Item Is Nothing Then 'Item

            Dim entryId As String
            entryId = Item.entryId
            If entryId <> "" Then
                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Sent: " & Item.Sent & ", entryID: " & entryId
                Dim handler As Object
                For Each handler In InspectorHandlers
                    If Not handler Is Nothing Then
                        If (handler.mail.CreationTime = Item.CreationTime _
                            And handler.mail.Subject = Item.Subject _
                            And handler.mail.Size = Item.Size _
                            And handler.mail.Recipients.Count = Item.Recipients.Count _
                            And handler.mail.Attachments.Count = Item.Attachments.Count) _
                            Or (handler.mail Is Item) Then
                                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector discovered: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                                handler.OnEntryIDReady entryId 'Item.entryID
                            Exit For
                        Else
                            If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector try to discovery: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                        End If
                    End If
                Next
            End If

        End If 'Item

        On Error GoTo 0

    End If

End Sub

Private Sub DraftsItems_ItemAddOld(ByVal Item As Object)

    If TypeOf Item Is Outlook.mailItem Then

        'On Error Resume Next

        If Not Item Is Nothing Then 'Item

            Dim entryId As String
            entryId = Item.entryId
            If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Sent: " & Item.Sent & ", entryID: " & entryId

            If entryId <> "" Then
                Dim handler As Object
                For Each handler In InspectorHandlers
                    If Not handler Is Nothing Then
                        If (handler.mail.CreationTime = Item.CreationTime _
                            And handler.mail.Subject = Item.Subject _
                            And handler.mail.Size = Item.Size _
                            And handler.mail.Recipients.Count = Item.Recipients.Count _
                            And handler.mail.Attachments.Count = Item.Attachments.Count) _
                            Or (handler.mail Is Item) Then
                                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector discovered: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                                handler.OnEntryIDReady entryId 'Item.entryID
                            Exit For
                        Else
                            If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector try to discovery: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                        End If
                    End If
                Next
            End If

            'TrackingTag - Example
                'Dim entryIDStr As String
                'entryIDStr = entryID
                'If entryIDStr = "" Then entryIDStr = "unknown"
                'Dim tag As Outlook.UserProperty
                'Set tag = Item.UserProperties.Find("TrackingTag")
                'If Err.Number <> 0 Then
                '    If Err.Number = -2147221233 Then
                '        If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Message Deleted or sended. Skip processing: entryID: " & entryIDStr
                '    Else
                '        If LogEnabled Then LogToFile "DraftsItems_ItemAdd: TrackingTag ERROR: " & Err.Number & " - " & Err.Description
                '    End If
                '    Err.Clear
                '    On Error GoTo 0
                '    Exit Sub
                'Else
                '    If Not tag Is Nothing Then
                '        Dim key As String
                '        key = tag.value
                '        If InspectorHandlers.exists(key) Then
                '            InspectorHandlers(key).OnEntryIDReady entryID 'Item.entryID
                '        End If
                '    Else
                '        If LogEnabled Then LogToFile "DraftsItems_ItemAdd: TrackingTag empty. Skip processing."
                '    End If
                'End If
            'TrackingTag

        End If 'Item

        'On Error GoTo 0

    End If

End Sub

Private Sub CleanupEmptyDrafts(mail As Outlook.mailItem) 'mail - excluding current opened message
    If Not mDraftsToDelete Is Nothing Then
        If LogEnabled Then LogToFile "CleanupEmptyDrafts: Processing Drafts deletion queue"
        Dim draft As Outlook.mailItem
        Dim deletedDraftentryID As String, entryId As String
        Dim checkedCount As Long, deletedCount As Long, i As Long
        On Error Resume Next
        entryId = mail.entryId
        On Error GoTo 0
        For i = mDraftsToDelete.Count To 1 Step -1
            checkedCount = checkedCount + 1
            Set draft = mDraftsToDelete(i)
            If Not draft Is Nothing Then
                If Not mail Is draft Then
                    ' --- Reading  entryID ---
                    On Error Resume Next
                    deletedDraftentryID = draft.entryId
                    If Err.Number <> 0 Then
                        If LogEnabled Then LogToFile "CleanupEmptyDrafts: Error reading deletedDraftentryID: " & Err.Number & " - " & Err.Description
                        deletedDraftentryID = ""
                        Err.Clear
                    End If
                    On Error GoTo 0
                    ' --- Deleting ---
                    If deletedDraftentryID <> "" And entryId <> "" Then
                        If deletedDraftentryID <> entryId Then
                            On Error Resume Next
                            'draft.Delete
                            DeletePermanently draft, True
                            If Err.Number <> 0 Then
                                If LogEnabled Then LogToFile "CleanupEmptyDrafts: Error deleting Draft: " & Err.Number & " - " & Err.Description
                                Err.Clear
                            Else
                                deletedCount = deletedCount + 1
                                If LogEnabled Then LogToFile "CleanupEmptyDrafts: Delete Draft success: " & deletedDraftentryID
                            End If
                            RemoveOpenedMessageFromDat deletedDraftentryID
                            On Error GoTo 0
                        End If
                    End If
                End If
            End If
        Next i
        Set mDraftsToDelete = New Collection
        If LogEnabled Then LogToFile "CleanupEmptyDrafts: Drafts checked: " & checkedCount & ", deleted: " & deletedCount
    End If
End Sub

Public Sub DeletePermanently(Item As Outlook.mailItem, doLog As Boolean)
    
    Dim DeletedFolder As Outlook.folder
    Dim itm As Object
    Dim ns As Outlook.NameSpace
    Dim eid As String
    Dim Subj As String
    
    ' DeletedFolder
    Set ns = Application.Session
    Set DeletedFolder = ns.GetDefaultFolder(olFolderDeletedItems)

    On Error Resume Next

    ' Moving item to DeletedFolder
    Set itm = Item.Move(DeletedFolder)
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "DeletePermanently: Moving to DeletedFolder Error: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If
    eid = itm.entryId
    
        'Test
        If LogEnabled Then LogToFile "DeletePermanently: " & eid

    ' Deleting Item from DeletedFolder
    Set itm = ns.GetItemFromID(eid)
    If itm Is Nothing Then Exit Sub
    eid = itm.entryId
    Subj = itm.Subject
    itm.Delete
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "DeletePermanently: Deletion Error: " & Err.Number & " - " & Err.Description
        Err.Clear
    Else
        If doLog Then If LogEnabled Then LogToFile "DeletePermanently: Succesfully Deleted: Subj: '" & Subj & "', entryID: " & eid
    End If
    
    On Error GoTo 0

End Sub
' === Drafts processing ===

' === Remembering opened messages subsystem ===
Function GetMessageSize(mail As Outlook.mailItem) As Long
    On Error Resume Next
    Dim pa As Outlook.PropertyAccessor
    Set pa = mail.PropertyAccessor
    
    ' PR_MESSAGE_SIZE = &H0E080003
    GetMessageSize = pa.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x0E080003")
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "GetMessageSize(): Error."
        GetMessageSize = 0
        Err.Clear
    End If
End Function

Private Sub LoadRestoreQueue()
    Dim fso As Object
    Dim ts As Object
    Dim line As String

    Set mRestoreQueue = New Collection
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(datPath) Then
        Exit Sub
    Else
        If LogEnabled Then LogToFile "LoadRestoreQueue(): Loading saved EntryID's"
    End If
    
    Set ts = fso.OpenTextFile(datPath, 1)
    
    Do While Not ts.AtEndOfStream
        line = Trim(ts.ReadLine)
        If line <> "" Then
            mRestoreQueue.Add line
            If LogEnabled Then LogToFile "LoadRestoreQueue(): Load saved EntryID: " & line
        End If
    Loop
    ts.Close

    If mRestoreQueue.Count > 0 Then
        mIsAutoOpened = True
        'Wait mWaitBeforeROM seconds wait before start
        If LogEnabled Then LogToFile "LoadRestoreQueue(): Wait " & mWaitBeforeROM & " secs before continue. Can be processed " & mRestoreQueue.Count & " messages."
        Dim t As Single
        t = Timer
        Do While Timer < t + mWaitBeforeROM
            'DoEvents ' Outlook Can processing events
        Loop
    End If

End Sub

Private Sub RestoreOpenedMessages()
    If LogEnabled Then LogToFile "RestoreOpenedMessages():"
    LoadRestoreQueue
    If mIsAutoOpened Then
        ReadEntryIdFromTmp 'In Globals
        If mShow_omWarning Then '#1
            If Not omWarning Is Nothing Then '#2
            'Open MsgBox: Âíèìàíèå! Outlook îòêðûâàåò ðàíåå îòêðûòûå ñîîáùåíèÿ. Ïîæàëóéñòà ïîäîæäèòå!
                omWarning.Show vbModeless
                If mRestoreQueue.Count > 0 Then
                    omWarning.Caption = "Outlook Messages Tracking System version " & omtsVersion
                    omWarning.Label4.Caption = "Áóäåò îòêðûòî " & mRestoreQueue.Count & " ñîîáùåíèé."
                    omWarning.Label4.Font.Size = 14
                    omWarning.Label4.TextAlign = fmTextAlignCenter
                    omWarning.Label5.Caption = "Ïîäãîòîâêà..."
                    omWarning.Label5.Font.Size = 14
                    omWarning.Label5.TextAlign = fmTextAlignCenter
                    omWarning.Show vbModeless
                    LogToFile "RestoreOpenedMessages(): " & mRestoreQueue.Count & " messages will be opened."
                Else
                    LogToFile "RestoreOpenedMessages(): Nothing to open."
                    Exit Sub
                End If
                Dim t As Single
                t = Timer
                Do While Timer < t + mWaitBeforeROM
                    DoEvents
                Loop
            'Open Messages
                OpenMessagesFromQueue
            'Wait
                'Unload omWarning
                t = Timer
                Do While Timer < t + 1
                    DoEvents
                Loop
            'Change MsgBox Text
                If mIsAutoOpenedSuccess Then
                    LogToFile "RestoreOpenedMessages(): Success: Opened: " & mOpenedMessagesCount & ", Skipped: " & mSkippedMessagesCount & ", Failed: " & mFailedMessagesCount
                    omWarning.Label2.Caption = "Áûëè óñïåøíî îòêðûòû " & mOpenedMessagesCount & " ñîîáùåíèé."
                    omWarning.Label2.Font.Size = 14
                    omWarning.Label3.Caption = "Ïðîïóùåíî " & mSkippedMessagesCount & " ñîîáùåíèé."
                    omWarning.Label3.Font.Size = 14
                    omWarning.Label4.Caption = "Ñ îøèáêîé " & mFailedMessagesCount & " ñîîáùåíèé."
                    omWarning.Label4.Font.Size = 14
                    omWarning.Label5.Caption = ""
                    omWarning.Label5.Font.Size = 14
                    If mEntryIdHasFailed Then
                        omWarning.Label5.Caption = "Ïðîáëåìíîå ñîîáùåíèå äàòà: " & mEntryIdNotOpenedDate
                        omWarning.Label5.Font.Size = 14
                        omWarning.Label6.Caption = "Òåìà: " & mEntryIdNotOpenedSubj
                        omWarning.Label6.Font.Size = 14
                    Else
                        omWarning.Label5.Caption = "Ïðîáëåìíûõ ñîîáùåíèé íåò."
                        omWarning.Label5.Font.Size = 14
                        omWarning.Label6.Caption = ""
                        omWarning.Label6.Font.Size = 14
                    End If
                    omWarning.Label1.TextAlign = fmTextAlignCenter
                    omWarning.Label2.TextAlign = fmTextAlignCenter
                    omWarning.Label3.TextAlign = fmTextAlignCenter
                    omWarning.Label4.TextAlign = fmTextAlignCenter
                    omWarning.Label5.TextAlign = fmTextAlignCenter
                    omWarning.Label6.TextAlign = fmTextAlignCenter
                    omWarning.Show vbModeless
                    DeleteEntryIdTmp
                End If
                If mEntryIdHasFailed Then
                    mWaitBeforeOmWarnClosed = mWaitBeforeROM * 2
                End If
            'Wait
                t = Timer
                Do While Timer < t + mWaitBeforeOmWarnClosed
                    DoEvents
                Loop
            'Close MsgBox
                Unload omWarning
            'Focused to Outlook Main Window
                Dim expl As Outlook.Explorer
                Set expl = Application.ActiveExplorer
                If Not expl Is Nothing Then
                    expl.Activate
                End If
            End If '#2
        Else '#1
        'Open Messages
            OpenMessagesFromQueue
        End If '#1
    End If
End Sub

Private Sub OpenMessagesFromQueue()
    
    If mRestoreQueue Is Nothing Then
        mIsAutoOpened = False
        Exit Sub
    End If
    
    If Not mIsAutoOpened Then Exit Sub
    
    Dim procmsgcount As Integer
    Dim procmsgnum As Integer
    Dim entryIDsProcessed As New Collection
    
    procmsgcount = mRestoreQueue.Count
    procmsgnum = 0
    
    If LogEnabled Then
            LogToFile "OpenMessagesFromQueue(): Begin."
            LogToFile "OpenMessagesFromQueue(): ============="
    End If
    
    Do While mRestoreQueue.Count > 0

        Dim entryId As String
        Dim mail As Outlook.mailItem
        Dim Inspector As Outlook.Inspector
        Dim t As Single
        Dim sizeBytes As Long
        Dim delay As Single
        Dim isOpened As Boolean
        Dim isMsgDup As Boolean
        Dim itmId As Variant
        Dim tmpEid As String
        
        isOpened = False
        isMsgDup = False
       
        entryId = mRestoreQueue(1)
        mRestoreQueue.Remove 1

        procmsgnum = procmsgnum + 1
        If mShow_omWarning Then '#1
            If Not omWarning Is Nothing Then '#2
                omWarning.Label4.Caption = "Îòêðûâàåòñÿ ñîîáùåíèå " & procmsgnum & " èç " & procmsgcount
                omWarning.Label4.Font.Size = 14
                omWarning.Label4.TextAlign = fmTextAlignCenter
                omWarning.Show vbModeless
            End If '#2
        End If '#1

        If LogEnabled Then LogToFile "OpenMessagesFromQueue(): Opening message: [" & procmsgnum & "/" & procmsgcount & "]: " & entryId
        
        If HasFailedEntryIdInTmp(entryId) Then
            LogToFile "OpenMessagesFromQueue(): HasFailedEntryIdInTmp: Skip failed message: [" & procmsgnum & "/" & procmsgcount & "]: " & entryId
            RemoveOpenedMessageFromDat entryId
            mEntryIdHasFailed = True
            mFailedMessagesCount = mFailedMessagesCount + 1
            GoTo NextEntry
        End If
        
        'Add temporary
            SaveEntryIdToTmp entryId 'Globals
        'Add temporary

        On Error Resume Next
        Set mail = Application.Session.GetItemFromID(entryId)
        If Err.Number <> 0 Then
            LogToFile "OpenMessagesFromQueue(): GetItemFromID: ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If

        If Not mail Is Nothing Then '1
            tmpEid = mail.entryId
            If Err.Number <> 0 Then
                LogToFile "OpenMessagesFromQueue(): mail.entryId ERROR: " & Err.Number & " - " & Err.Description
                Err.Clear
                mFailedMessagesCount = mFailedMessagesCount + 1
                GoTo NextEntry:
            End If
            
            If entryId <> mail.entryId Then
                If tmpEid <> "" Then
                    LogToFile "OpenMessagesFromQueue(): WARNING: The requested entryId does not match the actual entryId: " & entryId
                    LogToFile "OpenMessagesFromQueue(): WARNING: Changing to actual: " & tmpEid
                    mIsAutoOpened = False
                    RemoveOpenedMessageFromDat entryId
                    entryId = tmpEid
                    AddOpenedMessageToDat entryId
                    mIsAutoOpened = True
                Else
                    LogToFile "OpenMessagesFromQueue(): WARNING: mail.entryId is EMPTY. Skip."
                    mFailedMessagesCount = mFailedMessagesCount + 1
                    GoTo NextEntry:
                End If
            End If

            For Each itmId In entryIDsProcessed
                If itmId = mail.entryId Then
                    LogToFile "OpenMessagesFromQueue(): WARNING: The requested message already opened. Skip: " & mail.entryId
                    mSkippedMessagesCount = mSkippedMessagesCount + 1
                    isMsgDup = True
                    Exit For
                End If
            Next
            
            If isMsgDup Then
                GoTo NextEntry:
            End If
            
            If LogEnabled Then
                Dim msgDate As Date
                If mail.Sent = True Then
                    msgDate = mail.SentOn
                Else
                    msgDate = mail.ReceivedTime
                End If
                LogToFile "OpenMessagesFromQueue(): Msg entryId: " & mail.entryId
                LogToFile "OpenMessagesFromQueue(): Msg Date: " & msgDate
                LogToFile "OpenMessagesFromQueue(): Msg Subj: " & mail.Subject
            End If
           
           ' --- Get size ---
            sizeBytes = GetMessageSize(mail)
            If LogEnabled Then LogToFile "OpenMessagesFromQueue(): Msg size: " & sizeBytes & " bytes"
            
            ' --- Calc delay ---
            Dim sizeMB As Double
            sizeMB = sizeBytes / 1024 / 1024
            delay = 0.5 + (sizeMB * 0.8)
            If delay > 2 Then delay = 2

            If LogEnabled Then LogToFile "OpenMessagesFromQueue(): Calculated delay: " & delay & " sec"

            ' --- PreLoad ---
            'Dim msgSubj As String
            'Dim msgBody As Variant
            'msgSubj = mail.Subject ' Subj
            'If mail.BodyFormat = olFormatRichText Then
            '    msgBody = mail.RTFBody ' RTF
            'Else
            '    msgBody = mail.Body ' Plain text / HTML
            'End If
            
            ' --- Load and View ---
            Set Inspector = mail.GetInspector
            Inspector.Display
            
            ' --- Wait --- 1/2
            t = Timer
            Do While Timer < t + (delay / 2)
                DoEvents
            Loop
            
            If Not Inspector Is Nothing Then
                tmpEid = Inspector.CurrentItem.entryId
                If Err.Number <> 0 Then
                    LogToFile "OpenMessagesFromQueue(): Inspector.CurrentItem.entryId ERROR: " & Err.Number & " - " & Err.Description
                    Err.Clear
                    mFailedMessagesCount = mFailedMessagesCount + 1
                    GoTo NextEntry:
                End If
                If tmpEid = entryId Then
                    isOpened = True
                Else
                    LogToFile "OpenMessagesFromQueue(): Inspector.CurrentItem.entryId: Empty or does not match."
                    isOpened = False
                End If
            End If

            ' --- Cleanup ---
            'msgSubj = ""
            'msgBody = Empty

            If isOpened Then '2
                mOpenedMessagesCount = mOpenedMessagesCount + 1
                If LogEnabled Then LogToFile "OpenMessagesFromQueue(): Opened message: [" & mOpenedMessagesCount & "]: [" & procmsgnum & "/" & procmsgcount & "]: " & entryId
                entryIDsProcessed.Add entryId
            Else '2
                mFailedMessagesCount = mFailedMessagesCount + 1
                LogToFile "OpenMessagesFromQueue(): Can't open: [Opening Error]: [" & procmsgnum & "/" & procmsgcount & "]: " & entryId
                RemoveOpenedMessageFromDat entryId
            End If '2
       
        Else '1
            mFailedMessagesCount = mFailedMessagesCount + 1
            LogToFile "OpenMessagesFromQueue(): Can't open: [Not Exist]: [" & procmsgnum & "/" & procmsgcount & "]: " & entryId
            RemoveOpenedMessageFromDat entryId
        End If '1
        
        If Err.Number <> 0 Then
            mFailedMessagesCount = mFailedMessagesCount + 1
            If LogEnabled Then LogToFile "OpenMessagesFromQueue(): ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
        
        If mShow_omWarning Then '#1
            If Not omWarning Is Nothing Then '#2
                omWarning.Label5.Caption = "Óñïåõ: " & mOpenedMessagesCount & ", Ïðîïóñê: " & mSkippedMessagesCount & ", Ñáîé: " & mFailedMessagesCount
                omWarning.Label5.Font.Size = 14
                omWarning.Label5.TextAlign = fmTextAlignCenter
                omWarning.Show vbModeless
            End If '#2
        End If '#1
        
        ' --- Wait --- 1/2
        t = Timer
        Do While Timer < t + (delay / 2)
            DoEvents
        Loop

NextEntry:
    If LogEnabled Then LogToFile "OpenMessagesFromQueue(): ============="
    Err.Clear
    On Error GoTo 0
    Loop
    
    mIsAutoOpenedSuccess = True
    mIsAutoOpened = False

    If LogEnabled Then LogToFile "OpenMessagesFromQueue(): End."
    Err.Clear
    On Error GoTo 0

End Sub
' === Remembering opened messages subsystem end ===

''' Under Construction
Sub ShowTrackingStatus()
    Dim statusText As String
    If TrackingEnabled Then
        statusText = "Message Tracking Enabled"
    Else
        statusText = "Message Tracking Disabled"
    End If
    'Add Message Tracking status to header or status bar of window 'Under Construction
End Sub

Sub SetupTrackingColumns()
    'Add Tracking columns to current view and change colomns names 'Under Construction
End Sub
'''Under Construction


