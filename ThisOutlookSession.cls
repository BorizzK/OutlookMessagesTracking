VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisOutlookSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'===================
' ThisOutlookSession
'===================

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

Private mWaitBeforeROM As Long
Private mIsAutoOpened As Boolean

Dim WithEvents mInspectors As Outlook.Inspectors
Attribute mInspectors.VB_VarHelpID = -1
Private WithEvents DraftsItems As Outlook.Items
Attribute DraftsItems.VB_VarHelpID = -1
Private mRestoreQueue As Collection 'Remembering opened messages subsystem

Private Sub Application_Startup()
    
    Dim cat As Outlook.Category
    mWaitBeforeROM = 3 'Seconds to wait before restore opened messages
    mIsAutoOpened = False 'Signal about Autoopen messages
    
    LoadDefaultSettings 'Globals

    InitialReadingLogConfig 'Globals

    If LogEnabled Then
        LogToFile mApplicationHeaderString 'Defined in Globals
        LogToFile "Application_Startup(): Initializing."
    End If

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
        AddSettingsButtonExplorer
    'Button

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
    
    'Remembering opened messages subsystem
    If RememberMsgsEnabled Then
        Dim cmdLine As String
        cmdLine = Command$
        If InStr(1, cmdLine, "/restore", vbTextCompare) = 0 Then
            ' No Restore option '/restore'
            If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Initializing."
            RestoreOpenedMessages
            If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Initialized."
        End If
    Else
        If LogEnabled Then LogToFile "Application_Startup(): Remembering opened messages subsystem: Disabled."
    End If

    Set mMyStore = Application.Session.GetDefaultFolder(olFolderInbox).store 'mMyStore defined in Globals
    If LogEnabled Then LogToFile "Application_Startup(): Current mailbox: " & Application.Session.CurrentUser.Address & ", StoreID: " & mMyStore.StoreID

    If LogEnabled Then LogToFile "Application_Startup(): Initialized."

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
            Dim entryID As String
            entryID = mail.entryID
            'Inspector Handlers
            Dim NewRomInspectorHandler As RomInspectorHandler 'Remeber Opened Messages (Rom) and Categorization (optional)
            Dim NewTrackInspectorHandler As trackInspectorHandler 'Tracking
            Dim InspectorKey As String
        'Init variables
       
        'Begin
            If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector:"
            CleanupEmptyDrafts mail 'Cleanup empy Drafts 'mail is exclude 'Must be moved to Globals
        'Begin
       
        'Check mailbox
            If Not EnableProcessingInForeignMailbox Then
                If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Checking Mailbox."
                If IsMyMailbox(mail) Then
                    If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Own Mailbox."
                Else
                    If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: Foreign Mailbox: Skip."
                    Exit Sub
                End If
            End If
        'Check mailbox
        
        '#1
        If mail.Sent = True Then 'Regular sended/recivied message
            
            If TrackingEnabled Then 'Tracking Enabled
                ' --- Track inspector with TrackInspectorHandler class ---
                If LogEnabled Then LogToFile "NewInspector: Messages Tracking Enabled:"
                Set NewTrackInspectorHandler = InitializeNewTrackInspector(Inspector, "Msg")
                InspectorKey = NewTrackInspectorHandler.InspectorKey
                If LogEnabled Then
                    LogToFile "NewInspector: Open Saved message: Key: " & InspectorKey & ", entryID: " & mail.entryID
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
                        LogToFile "NewRomInspector: Open Saved message: Key: " & InspectorKey & ", entryID: " & mail.entryID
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

           If entryID = "" Then 'New empty/reply/forward not saved Draft
                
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
                    If Len(Trim$(mail.Subject)) = 0 And Len(mail.Body) < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                        LogToFile "NewInspector: Open New Clear Draft Message:"
                    Else
                        If Len(Trim$(mail.Subject)) <> 0 Then
                            LogToFile "NewInspector: Open New Draft Message: " & ", Subj: " & mail.Subject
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
                    LogToFile "NewInspector: Open Saved Draft message: Key: " & InspectorKey & ", entryID: " & mail.entryID
                    If Len(Trim$(mail.Subject)) <> 0 Then
                        LogToFile "NewInspector: Open Saved Draft Message: Key: " & InspectorKey & ", Subj: " & mail.Subject
                    End If
                End If

            End If
        
        End If

        If LogEnabled Then LogToFile "NewInspector: Initialize new Inspector: End. Opened Inspectors summary: " & InspectorHandlers.Count

    End If

End Sub

Private Function InitializeNewRomInspector(ByVal Inspector As Outlook.Inspector, inspType As String) As RomInspectorHandler
    LogToFile "NewInspector: InitializeNewRomInspector: Initialize new RomInspectorHandler:"
    Dim NewRomInspectorHandler As RomInspectorHandler
    Set NewRomInspectorHandler = New RomInspectorHandler
    NewRomInspectorHandler.Init Inspector, inspType 'Sub Init in RomInspectorHandler class
    InspectorHandlers.Add NewRomInspectorHandler, NewRomInspectorHandler.InspectorKey 'InspectorHandlers Declared in module Globals, Removing in DestroyClass() in Class module: RomInspectorHandler: [Outlook calls Class_Terminate()]
    Set InitializeNewRomInspector = NewRomInspectorHandler
End Function

Private Function InitializeNewTrackInspector(ByVal Inspector As Outlook.Inspector, inspType As String) As trackInspectorHandler
    LogToFile "NewInspector: InitializeNewTrackInspector Initialize new TrackInspectorHandler:"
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

        Dim entryID As String
        Dim entryIDStr As String
        Dim TrackingTag As String
        Dim TrackingTagStr As String
        Dim prop As Outlook.UserProperty
        On Error Resume Next
        'Set prop = Item.UserProperties.Find("TrackingTag")
        entryID = Item.entryID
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
        
        entryIDStr = entryID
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

        If entryID = "" Then
            entryIDStr = Item.entryID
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

Public Function IsMyMailbox(mail As Outlook.mailItem) As Boolean
    Dim mailStore As Outlook.store
    Dim mailParent As Outlook.MAPIFolder
    Dim storeType As OlExchangeStoreType

    If LogEnabled Then LogToFile "IsMyMailbox: Checking the target mailbox: mIsAutoOpened=" & mIsAutoOpened
    
    'On Error GoTo errHandler
    On Error Resume Next

    If mail Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mail is empty. Terminate all checks."
        GoTo errHandler
    Else
        'If LogEnabled Then LogToFile "IsMyMailbox: current mail is OK."
    End If
    Set mailParent = mail.Parent
    If mailParent Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mailParent:mail.Parent is empty. Terminate all checks."
        GoTo errHandler
    Else
        'If LogEnabled Then LogToFile "IsMyMailbox: current mailParent:mail.Parent is OK."
    End If
    Set mailStore = mailParent.store
    If mailStore Is Nothing Then
        If LogEnabled Then LogToFile "IsMyMailbox: current mailStore:mailParent.store is empty. Terminate all checks."
        GoTo errHandler
    Else
        'If LogEnabled Then LogToFile "IsMyMailbox: current mailStore:mailParent.store is OK."
    End If

    If mailStore.StoreID <> "" Then
        'If LogEnabled Then LogToFile "IsMyMailbox: current mailStore.StoreID is OK: " & mailStore.StoreID
    Else
        If LogEnabled Then LogToFile "IsMyMailbox: current mailStore.StoreID is empty. Terminate all checks."
        GoTo errHandler
    End If
    
    If mMyStore.StoreID <> "" Then
        'If LogEnabled Then LogToFile "IsMyMailbox: current mMyStore.StoreID is OK: " & mMyStore.StoreID
    Else
        If LogEnabled Then LogToFile "IsMyMailbox: current mMyStore.StoreID is empty. Terminate all checks."
        GoTo errHandler
    End If
    
    storeType = mailStore.ExchangeStoreType
    If Err.Number = 0 Then
        'If LogEnabled Then LogToFile "IsMyMailbox: current storeType:mailStore.ExchangeStoreType is OK."
    Else
        If LogEnabled Then LogToFile "IsMyMailbox: current storeType:mailStore.ExchangeStoreType is empty. Terminate all checks."
        GoTo errHandler
    End If
    
    On Error GoTo errHandler
    ' Compare store IDs directly (safe for Outlook 2010)
    If mailStore.StoreID = mMyStore.StoreID Then
        If LogEnabled Then LogToFile "IsMyMailbox: This is my Exchange mailbox: StoreID: " & mMyStore.StoreID
        IsMyMailbox = True
    ElseIf storeType = olExchangeMailbox Then
        If LogEnabled Then LogToFile "IsMyMailbox: This is not my Exchange mailbox: StoreID: " & mailStore.StoreID
        IsMyMailbox = False
    Else
        ' Local PST/OST is considered my own
        If LogEnabled Then LogToFile "IsMyMailbox: Local store (PST/OST) detected"
        IsMyMailbox = True
    End If
    On Error GoTo 0
    If Err.Number <> 0 Then Err.Clear
    Exit Function
    
errHandler:
    If LogEnabled Then
        If Err.Number <> 0 Then
            LogToFile "IsMyMailbox: ERROR: " & Err.Number & " - " & Err.Description
        End If
    End If
    Err.Clear
    On Error GoTo 0
    IsMyMailbox = True

End Function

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

            Dim entryID As String
            entryID = Item.entryID
            If entryID <> "" Then
                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Sent: " & Item.Sent & ", entryID: " & entryID
                Dim handler As Object
                For Each handler In InspectorHandlers
                    If Not handler Is Nothing Then
                        If (handler.mail.CreationTime = Item.CreationTime _
                            And handler.mail.Subject = Item.Subject _
                            And Len(handler.mail.Body) = Len(Item.Body) _
                            And handler.mail.Recipients.Count = Item.Recipients.Count _
                            And handler.mail.Attachments.Count = Item.Attachments.Count) _
                            Or (handler.mail Is Item) Then
                                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector discovered: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                                handler.OnEntryIDReady entryID 'Item.entryID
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

            Dim entryID As String
            entryID = Item.entryID
            If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Sent: " & Item.Sent & ", entryID: " & entryID

            If entryID <> "" Then
                Dim handler As Object
                For Each handler In InspectorHandlers
                    If Not handler Is Nothing Then
                        If (handler.mail.CreationTime = Item.CreationTime _
                            And handler.mail.Subject = Item.Subject _
                            And Len(handler.mail.Body) = Len(Item.Body) _
                            And handler.mail.Recipients.Count = Item.Recipients.Count _
                            And handler.mail.Attachments.Count = Item.Attachments.Count) _
                            Or (handler.mail Is Item) Then
                                If LogEnabled Then LogToFile "DraftsItems_ItemAdd: Inspector discovered: Key: " & handler.InspectorKey & " H.M: " & handler.mail.CreationTime & " = Draft: " & Item.CreationTime
                                handler.OnEntryIDReady entryID 'Item.entryID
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
        Dim deletedDraftentryID As String, entryID As String
        Dim checkedCount As Long, deletedCount As Long, i As Long
        On Error Resume Next
        entryID = mail.entryID
        On Error GoTo 0
        For i = mDraftsToDelete.Count To 1 Step -1
            checkedCount = checkedCount + 1
            Set draft = mDraftsToDelete(i)
            If Not draft Is Nothing Then
                If Not mail Is draft Then
                    ' --- Reading  entryID ---
                    On Error Resume Next
                    deletedDraftentryID = draft.entryID
                    If Err.Number <> 0 Then
                        If LogEnabled Then LogToFile "CleanupEmptyDrafts: Error reading deletedDraftentryID: " & Err.Number & " - " & Err.Description
                        deletedDraftentryID = ""
                        Err.Clear
                    End If
                    On Error GoTo 0
                    ' --- Deleting ---
                    If deletedDraftentryID <> "" And entryID <> "" Then
                        If deletedDraftentryID <> entryID Then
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
    
    Dim DeletedFolder As Outlook.Folder
    Dim itm As Object
    Dim ns As Outlook.NameSpace
    Dim eid As String
    Dim subj As String
    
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
    eid = itm.entryID
    
        'Test
        If LogEnabled Then LogToFile "DeletePermanently: " & eid

    ' Deleting Item from DeletedFolder
    Set itm = ns.GetItemFromID(eid)
    If itm Is Nothing Then Exit Sub
    eid = itm.entryID
    subj = itm.Subject
    itm.Delete
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "DeletePermanently: Deletion Error: " & Err.Number & " - " & Err.Description
        Err.Clear
    Else
        If doLog Then If LogEnabled Then LogToFile "DeletePermanently: Succesfully Deleted: Subj: '" & subj & "', entryID: " & eid
    End If
    
    On Error GoTo 0

End Sub
' === Drafts processing ===

' === Remembering opened messages subsystem ===
Private Sub RestoreOpenedMessages()
    If LogEnabled Then LogToFile "RestoreOpenedMessages():"
    LoadRestoreQueue
    OpenNextMailFromQueue
End Sub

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
            DoEvents ' Outlook Can processing events
        Loop
    End If

End Sub

Private Sub OpenNextMailFromQueue()
    Dim entryID As String
    Dim mail As Outlook.mailItem
    Dim Inspector As Outlook.Inspector
    
    If mRestoreQueue Is Nothing Then
        mIsAutoOpened = False
        Exit Sub
    End If
    If mRestoreQueue.Count = 0 Then
        mIsAutoOpened = False
        Exit Sub
    End If
    If Not mIsAutoOpened Then Exit Sub
    
    entryID = mRestoreQueue(1)
    mRestoreQueue.Remove 1
    If LogEnabled Then LogToFile "OpenNextMailFromQueue(): Load: " & entryID

    On Error Resume Next
    Set mail = Application.Session.GetItemFromID(entryID)
    If Not mail Is Nothing Then
        Set Inspector = mail.GetInspector
        Inspector.Display
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "OpenNextMailFromQueue(): inspector.Display: ERROR: " & Err.Number & " - " & Err.Description
            RemoveOpenedMessageFromDat entryID
            Err.Clear
        Else
            If LogEnabled Then LogToFile "OpenNextMailFromQueue(): Open: " & entryID
        End If
    Else
        If LogEnabled Then LogToFile "OpenNextMailFromQueue(): Can't Open: " & entryID
        RemoveOpenedMessageFromDat entryID
    End If
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "OpenNextMailFromQueue(): ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    
    ' Small delay 200 ms before opening next mail
    Dim t As Single
    t = Timer
    Do While Timer < t + 0.2
        DoEvents
    Loop
    
    ' Recursive call until queue is empty
    OpenNextMailFromQueue
End Sub
' === Remembering opened messages subsystem ===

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
'Under Construction



