VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "trackInspectorHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'======================================
' Class module: TrackInspectorHandler:
'======================================

Option Explicit

'Declared in module Globals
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
' --- Parameters for Log rotation ---
'Public maxLogSize As Long ' = 1 ' 1 MB for example 'Defined in Globals 'Set in Application_Startup / Settings form
'Public maxLogCount As Integer ' = 10 ' Number of rotated files to keep 'Defined in Globals 'Set in Application Startup / Settings form
'Public LogRotateCheckInterval As Integer ' = 4 ' Hours ' Defined in Globals 'Set in Application_Startup and Settings file / Settings form

Public WithEvents Inspector As Outlook.Inspector
Attribute Inspector.VB_VarHelpID = -1
Public WithEvents mailItem As Outlook.mailItem
Attribute mailItem.VB_VarHelpID = -1
Public Activated As Boolean 'Activated
Public InspectorKey As String 'Unique ID
Public MailSubjectLen As Integer
Public MailBodyLen As Integer
Public MailBodySize As Long
Public MailRecipientsCount As Integer
Public MailAttachmentsCount As Integer
Public mIsDraft As Boolean
Public mWmIsDraftSaved As Boolean
Public mail As Outlook.mailItem
Public entryId As String
Public ConversationID As String
Public ConversationROOT As String
Public InternetID As String
'Public mInspectorHwnd As Long 'Outlook 2013+
Public mIsSended As Boolean
Public mIsDeleted As Boolean
Public mCurrentCategory As String
Private mIsInspOpened As Boolean 'True - Inspector_Activate, False - Inspector_Close
Private mInspectorType As String
Public mIsInMyMailBox As Boolean

Private Sub Class_Initialize()
    InspectorKey = Format(Now, "ddmmyyyyhhmmss") & Format(Int(Rnd * 100000000), "00000000")
    If LogEnabled Then LogToFile "Outlook.Inspector: Initialize: TrackInspectorHandler: Key: " & InspectorKey
    mIsSended = False
    mIsDeleted = False
    ConversationROOT = ""
    mIsInspOpened = True
    mWmIsDraftSaved = False
    mIsInMyMailBox = False
End Sub

Public Sub Init(ByVal Insp As Outlook.Inspector, inspType As String)
    Set Inspector = Insp
    Set mailItem = Inspector.CurrentItem
    mInspectorType = inspType
    If LogEnabled Then LogToFile "Outlook.Inspector: Init: TrackInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey
End Sub

Private Sub Class_Terminate()
    If LogEnabled Then LogToFile "Outlook.Inspector: Class_Terminate: TrackInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey
End Sub

Public Sub DestroyInspectorClass()
    
    If LogEnabled Then LogToFile "DestroyInspectorClass: TrackInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey & ", " & Inspector.Caption
    
    Dim h As Object
    On Error Resume Next
    Set h = InspectorHandlers(InspectorKey)
    On Error GoTo 0
    If Not h Is Nothing Then
        InspectorHandlers.Remove InspectorKey
    End If

End Sub

Public Sub MarkAsSended()
    If LogEnabled Then LogToFile "Outlook.Inspector: MarkAsSended: Type: " & mInspectorType & ", Key: " & InspectorKey & ", " & Inspector.Caption
    SetCurrentEntryID
    mIsSended = True
End Sub

Public Sub MarkAsDeleted()
    If LogEnabled Then LogToFile "Outlook.Inspector: MarkAsDeleted: Type: " & mInspectorType & ", Key: " & InspectorKey & ", " & Inspector.Caption
    SetCurrentEntryID
    mIsDeleted = True
End Sub

Public Sub SetCurrentEntryID()
    If entryId = "" Then
        On Error Resume Next
        If mail.entryId <> "" Then
            entryId = mail.entryId
        End If
        On Error GoTo 0
    End If
End Sub

' --- On Inspector activation ---
Private Sub Inspector_Activate()

    If TypeOf Inspector.CurrentItem Is Outlook.mailItem Then '1
    
        'Inspectors
        'Check Unique ID and exit if exists
        If Activated Then
             Exit Sub
        Else
            Activated = True
        End If

        mIsInspOpened = True
        
        'Dim Mail As Outlook.MailItem
        Dim prop As Outlook.UserProperty
        Dim parts() As String, outCats As String, i As Long
        
        Set mail = Inspector.CurrentItem
        If mail Is Nothing Then
            Exit Sub
        End If
        
        entryId = mail.entryId
        mIsDraft = False
        If mail.Sent = False Then mIsDraft = True

        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: Begin: Key: " & InspectorKey & ", " & Inspector.Caption
        'If LogEnabled Then LogToFile "Inspector_Activate: Hwnd=" & CStr(mInspectorHwnd) 'Outlook 2013+

        'Check mailbox
            If Not EnableProcessingInForeignMailbox Then
                If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: Checking Mailbox."
                If IsMyMailbox(mail) Then
                    If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: Own Mailbox."
                    mIsInMyMailBox = True
                Else
                    If RememberMsgsEnabled Then
                        If entryId <> "" Then
                            AddOpenedMessageToDat entryId
                        End If
                    End If
                    If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: Foreign Mailbox: Skip."
                    mIsInMyMailBox = False
                    Exit Sub
                End If
            End If
        'Check mailbox

        ConversationID = mail.ConversationIndex
        InternetID = GetInternetID(mail)
       'mInspectorHwnd = Inspector.Hwnd 'Outlook 2013+
        

        ' --- Determine editing or reading mode ---
        If mIsDraft = True Then '2 'If Mail.MessageClass = "IPM.Note.Draft" Then 'NOT WORKING
            ' Editing mode: Draft: new / reply / forward / draft
            
            'MailItem.UserProperties.Add "TrackingTag", olText, True
            'MailItem.UserProperties("TrackingTag").value = InspectorKey

            If LogEnabled Then
                LogToFile "Inspector_Activate: Editing mode: " & mail.MessageClass & ": " & Inspector.Caption
                LogToFile "Inspector_Activate: Editing mode: Creation time: " & mail.CreationTime
                LogToFile "Inspector_Activate: Editing mode: entryID: " & entryId
                LogToFile "Inspector_Activate: Editing mode: ConversationID: " & ConversationID
                LogToFile "Inspector_Activate: Editing mode: InternetID: " & InternetID
            End If
            
            ConversationROOT = GetConversationRoot(mail)
            If LogEnabled Then LogToFile "Inspector_Activate: Editing mode: ConversationROOT: " & ConversationROOT

            '..............................................................................................................................................................................
            
            If Not mIsAutoOpened Then
                'Remove custom fields
                Dim propName As Variant
                For Each propName In Array("FirstOpenedAt", "OpenedAt", "ClosedAt")
                    Set prop = mail.UserProperties.Find(propName)
                    If Not prop Is Nothing Then
                        prop.Delete
                        If LogEnabled Then LogToFile "Inspector_Activate: Editing mode: cleared PROP: " & propName
                    End If
                Next
                
                If EnableOpenedCategorization Then
                    ' Remove READING_CAT if exists
                    RemoveCategory mail, READING_CAT 'HasCategory and RemoveCategory defined in Globals
                    ' Add EDITING_CAT if not present
                    AddCategory mail, EDITING_CAT 'HasCategory and AddCategory defined in Globals
                    mCurrentCategory = EDITING_CAT
                End If
                
                If ConversationROOT <> "" Then
                    SaveParent ConversationROOT 'Save parent message 'If message have changes
                End If
                On Error Resume Next
                mail.Save
                On Error GoTo 0
            End If

            '..............................................................................................................................................................................
            
            'Remembering opened messages subsystem
            ' --- First Save by EntryID ---
                If Len(Trim$(mail.entryId)) > 0 Then
                    entryId = mail.entryId
                    If LogEnabled Then LogToFile "Inspector_Activate: Editing mode: entryID: " & entryId
                    If RememberMsgsEnabled Then
                        If entryId <> "" Then
                            AddOpenedMessageToDat entryId
                        End If
                    End If
                Else
                    If LogEnabled Then LogToFile "Inspector_Activate: Editing mode: entryID Unknown"
                End If
            'Remembering opened messages subsystem

            'Drafts control
            'Get Message properties
                MailSubjectLen = Len(Trim$(mail.Subject))
                'MailBodyLen = Len(Trim$(mail.Body))
                MailBodySize = mail.Size
                MailRecipientsCount = mail.Recipients.Count
                MailAttachmentsCount = mail.Attachments.Count
            'Drafts control

            '..............................................................................................................................................................................
        
        Else '2
            ' Reading mode: already sent/received message

            ConversationROOT = GetConversationRoot(mail)
            
            If LogEnabled Then
                LogToFile "Inspector_Activate: Reading mode: message: " & mail.MessageClass & ": " & Inspector.Caption
                LogToFile "Inspector_Activate: Reading mode: Creation time: " & mail.CreationTime
                LogToFile "Inspector_Activate: Reading mode: entryID: " & entryId
                LogToFile "Inspector_Activate: Reading mode: ConversationID: " & ConversationID
                LogToFile "Inspector_Activate: Reading mode: ConversationROOT: " & ConversationROOT
                LogToFile "Inspector_Activate: Reading mode: InternetID: " & InternetID
            End If
            
            If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: ConversationROOT: " & ConversationROOT
            
            '..............................................................................................................................................................................
            
            If Not mIsAutoOpened Then
                If EnableOpenedCategorization Then
                    ' Add READING_CAT if not present
                    AddCategory mail, READING_CAT 'HasCategory and AddCategory defined in Globals
                    mCurrentCategory = READING_CAT
                End If
                If TrackingEnabled Then
                    ' First open begin
                        Set prop = mail.UserProperties.Find("FirstOpenedAt")
                        If prop Is Nothing Then
                            ' Add prop
                            Set prop = mail.UserProperties.Add("FirstOpenedAt", olDateTime, True)
                            prop.value = Now
                            If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Add PROP: FirstOpenedAt: " & prop.value
                        ElseIf Year(prop.value) > 4000 Then
                            ' Fixing zeroed prop
                            prop.value = Now
                            If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Fixed PROP: FirstOpenedAt: " & prop.value
                        Else
                            If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Existing PROP : FirstOpenedAt: " & prop.value
                        End If
                    ' First open end
        
                    ' OpenedAt always updates
                    Set prop = mail.UserProperties.Find("OpenedAt")
                    If prop Is Nothing Then
                        Set prop = mail.UserProperties.Add("OpenedAt", olDateTime, True)
                        If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Add PROP: OpenedAt"
                    Else
                        If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Existing PROP: OpenedAt: " & prop.value
                    End If
                    prop.value = Now
                    If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Set PROP: OpenedAt: " & prop.value
        
                    ' Ensure ClosedAt exists
                    Set prop = mail.UserProperties.Find("ClosedAt")
                    If prop Is Nothing Then
                        Set prop = mail.UserProperties.Add("ClosedAt", olDateTime, True)
                        If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Add PROP: ClosedAt"
                    Else
                        If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: Existing PROP: ClosedAt: " & prop.value
                    End If
                    'On Error Resume Next
                    'mail.Save
                    'On Error GoTo 0
                Else
                    If LogEnabled Then LogToFile "Inspector_Activate: Messages Tracking Disabled. Skip processing custom time fields."
                End If
            Else
                If EnableOpenedCategorization Then
                    mCurrentCategory = READING_CAT
                End If
            End If

            '..............................................................................................................................................................................
            
            'Remembering opened messages subsystem
            ' --- Save by EntryID ---
                If Len(Trim$(mail.entryId)) > 0 Then
                    entryId = mail.entryId
                    If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: EntryID: " & entryId
                    If RememberMsgsEnabled Then
                        If entryId <> "" Then
                            AddOpenedMessageToDat entryId
                        End If
                    End If
                Else
                    If LogEnabled Then LogToFile "Inspector_Activate: Reading mode: entryID Unknown"
                End If
            'Remembering opened messages subsystem
        
            '..............................................................................................................................................................................
        
        End If '2
        
        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Is Draft: " & mIsDraft & ", Size: " & mail.Size
        
        '..............................................................................................................................................................................
       
        If Not mIsAutoOpened Then '3
            If TrackingEnabled Or EnableOpenedCategorization Then
                On Error Resume Next
                mail.Save
                If Err.Number <> 0 Then
                    If LogEnabled Then
                        LogToFile "Inspector_Activate: ERROR Saving mail: " & mail.Subject & " - " & Err.Number & " - " & Err.Description
                        If Err.Number = -2147221233 Then LogToFile "Inspector_Activate: Saving mail ERROR: The message may have been deleted, or the connection to the server may have been lost."
                    End If
                    Err.Clear
                Else
                    If LogEnabled Then LogToFile "Inspector_Activate: Saving mail: " & mail.Subject
                End If
                On Error GoTo 0
            End If
        Else '3
            If LogEnabled Then LogToFile "Inspector_Activate: Saving mail skip. mIsAutoOpened = " & mIsAutoOpened
        End If '3
        
        '..............................................................................................................................................................................
        
        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: End: Key: " & InspectorKey & ", " & Inspector.Caption
    
    End If '1

End Sub

' --- On Inspector close ---
Private Sub Inspector_Close()
    
    If TypeOf Inspector.CurrentItem Is Outlook.mailItem Then
        
        mIsInspOpened = False
        Dim isEdited As Boolean
        isEdited = False
        Dim doRemoveState As Boolean
        doRemoveState = True

        'Dim Mail As Outlook.MailItem
        Dim prop As Outlook.UserProperty
        Dim parts() As String, outCats As String, i As Long
        Set mail = Inspector.CurrentItem

        If LogEnabled Then
            LogToFile "Outlook.Inspector: Inspector_Close: Begin: Key: " & InspectorKey & ", " & Inspector.Caption
        End If

        'Check mailbox
            If Not EnableProcessingInForeignMailbox Then
                If mIsInMyMailBox Then
                    If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Own Mailbox."
                Else
                    If RememberMsgsEnabled Then
                        If entryId <> "" Then
                            RemoveOpenedMessageFromDat entryId
                        End If
                    End If
                    If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Foreign Mailbox: Skip."
                    GoTo Inspectorcloseend
                End If
            End If
        'Check mailbox

        'WIN API
        If mWmEndSession Then
            If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Closed by WM_ENDSESSION: Key: " & InspectorKey
            If Not mIsDeleted Then
                If mIsDraft Then
                    If RememberMsgsEnabled Then
                        If Not mWmIsDraftSaved Then
                            WmEndSessionSaveDraft
                        Else
                            If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Closed by WM_ENDSESSION: Key: " & InspectorKey & ", Draft already saved."
                        End If
                    End If
                End If
            End If
            doRemoveState = False
            GoTo Inspectorcloseend 'GoTo to end of SUB
        Else
            If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Closed by Inspector: Key: " & InspectorKey
        End If
        'WIN API
         
        'Block 0
        If Not mIsDeleted Then
            If Not mIsSended Then
                Dim exists As Outlook.mailItem
                On Error Resume Next
                If entryId = "" Then If Not mail Is Nothing Then entryId = mail.entryId
                If entryId <> "" Then
                    Set exists = Application.Session.GetItemFromID(entryId)
                    If exists Is Nothing Then
                        mIsDeleted = True
                        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: Was Deleted: " & Inspector.Caption
                    End If
                End If
                On Error GoTo 0
                Err.Clear
            End If
        End If
       
        'Block 1
        'Remembering opened messages subsystem
            ' --- Remove by EntryID ---
            On Error Resume Next
            If entryId = "" Then If Not mail Is Nothing Then entryId = mail.entryId
            On Error GoTo 0
            If entryId <> "" Then
                If RememberMsgsEnabled Then
                    On Error Resume Next
                    If Len(Trim$(entryId)) > 0 Then
                            If LogEnabled Then LogToFile "Inspector_Close: Call Remove EntryID from dat: " & entryId
                            If doRemoveState Then RemoveOpenedMessageFromDat entryId
                    End If
                    On Error GoTo 0
                    If Err.Number <> 0 Then
                        If LogEnabled Then LogToFile "Inspector_Close: Error block 1: " & Err.Number & " - " & Err.Description
                        Err.Clear
                    End If
                End If
            Else
                If LogEnabled Then LogToFile "Inspector_Close: entryID Unknown: " & Inspector.Caption
                DestroyInspectorClass
                Exit Sub
            End If
            ' --- Remove by EntryID ---
        'Remembering opened messages subsystem
         
        'Block 2
        If mIsSended Then
            If LogEnabled Then LogToFile "Inspector_Close: Mail alredy SENT. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If
        If mIsDeleted Then
            If LogEnabled Then LogToFile "Inspector_Close: Mail DELETED. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If
        
        'Block 3
        If mail Is Nothing Then
            LogToFile "Inspector_Close: Current Mail Item is EMPTY [3]. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If

       '..............................................................................................................................................................................
        
        'Block 4 'Need to rewrite
        If Not mDraftsToDelete Is Nothing Then
        End If

        'Block 5
        If mCurrentCategory <> "" Then
            If doRemoveState Then RemoveCategory mail, mCurrentCategory 'HasCategory and RemoveCategory defined in Globals
            'On Error Resume Next
            'mail.Save
            'On Error GoTo 0
        End If

        'Block 6
        'Update ClosedAt
        If TrackingEnabled Then
            On Error Resume Next
            If Not mIsDraft Then
                Set prop = mail.UserProperties.Find("ClosedAt")
                If prop Is Nothing Then
                    If LogEnabled Then LogToFile "Inspector_Close: Add PROP: ClosedAt"
                    Set prop = mail.UserProperties.Add("ClosedAt", olDateTime, True)
                End If
                prop.value = Now
                If LogEnabled Then LogToFile "Inspector_Close: Is not Draft: Set PROP: ClosedAt: " & prop.value
            Else
                If LogEnabled Then LogToFile "Inspector_Close: Is Draft: Skip PROP: ClosedAt"
            End If
            On Error GoTo 0
            If Err.Number <> 0 Then
                If LogEnabled Then LogToFile "Inspector_Close: Error block 6: " & Err.Number & " - " & Err.Description
                Err.Clear
            End If
        Else
            If LogEnabled Then LogToFile "Inspector_Close: Messages Tracking Disabled. Skip processing custom time fields."
        End If

        'Block 7
        On Error Resume Next
        Dim doDelete As Boolean
        Dim doSave As Boolean
        If mIsDraft Then
            'Drafts control
                isEdited = False
                If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Checking Draft: Size: " & mail.Size & ", entryId: " & entryId
               'If Len(Trim$(mail.Subject)) = 0 And Len(mail.Body) < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                If Len(Trim$(mail.Subject)) = 0 And mail.Size < emptyDraftSize And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                    If mDraftsToDelete Is Nothing Then Set mDraftsToDelete = New Collection
                    If entryId <> "" Then
                        If Not mail Is Nothing Then
                            mDraftsToDelete.Add mail
                            If Err.Number <> 0 Then
                                If LogEnabled Then LogToFile "Inspector_Close: Add Empty Draft to Deletion queue ERROR: " & Err.Number & " - " & Err.Description
                                Err.Clear
                            Else
                                If LogEnabled Then LogToFile "Inspector_Close: Add Empty Draft to Deletion queue: " & entryId
                            End If
                        Else
                            If LogEnabled Then LogToFile "Inspector_Close: Cannot add Empty Draft to Deletion queue because it has already been deleted"
                        End If
                    End If
                Else
                    If Len(Trim$(mail.Subject)) <> MailSubjectLen Then isEdited = True
                    'If Len(Trim$(mail.Body)) <> MailBodyLen Then isEdited = True
                    If mail.Size <> MailBodySize Then isEdited = True
                    If mail.Recipients.Count <> MailRecipientsCount Then isEdited = True
                    If mail.Attachments.Count <> MailAttachmentsCount Then isEdited = True
                    If isEdited Then
                        If LogEnabled Then LogToFile "Inspector_Close: Draft have changes: " & entryId
                    Else
                        If LogEnabled Then LogToFile "Inspector_Close: Draft not have changes: " & entryId
                    End If
                End If
            'Drafts control
        End If
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "Inspector_Close: Error block 7: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
        On Error GoTo 0

        'Block 8
        'Save Mail
        If Not mail Is Nothing Then
            On Error Resume Next
            mail.Save
            If Err.Number <> 0 Then
                If LogEnabled Then
                    LogToFile "Inspector_Close: Saving mail ERROR: " & Err.Number & " - " & Err.Description
                    If Err.Number = -2147221233 Then LogToFile "Inspector_Close: Saving mail ERROR: The message may have been deleted, or the connection to the server may have been lost."
                End If
                Err.Clear
            Else
                 If LogEnabled Then LogToFile "Inspector_Close: Saving mail: " & entryId
            End If
            On Error GoTo 0
        End If
        
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "Inspector_Close: Error block 8: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
        
        '..............................................................................................................................................................................
        
Inspectorcloseend:

        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: End: Key: " & InspectorKey & ", " & Inspector.Caption
    
        DestroyInspectorClass
    
    End If

End Sub

'Check categories 'If HasCategory(mail, READING_CAT) Then RemoveCategory mail, READING_CAT 'Defined in Globals
'RemoveCategory 'RemoveCategory mail, categoryname 'Defined in Globals

'Set entryID
Public Sub OnEntryIDReady(eid As String)
    If eid = "" Then
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: [eid] is empty: " & Inspector.Caption
        Exit Sub
    End If
    
    If entryId = "" Then
        
        'Error check
            If mail.entryId <> "" Then
                entryId = mail.entryId
                If entryId = eid Then
                    If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: Already set same mail.entryID: " & entryId
                Else
                    If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": ERROR: Already set diff mail.entryID: " & entryId & " >> " & eid
                End If
                Exit Sub
            End If
        'Error check

        'Set entryID 'mail.entryID can be set with little delay
            entryId = eid
            If mIsInspOpened Then
                If RememberMsgsEnabled Then
                    AddOpenedMessageToDat entryId
                End If
                If mIsDraft Then
                    If EnableOpenedCategorization Then
                        MarkAsEDIT
                        On Error Resume Next
                        mail.Save
                        On Error GoTo 0
                    End If
                End If
            End If
        'Set entryID
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": EntryID set: " & entryId
    
    ElseIf entryId = eid Then
        
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: Already set same EntryID: " & entryId
    
    Else
        
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": ERROR: Already set diff EntryID: " & entryId & " >> " & eid
    
    End If

End Sub

Public Sub SetEntryID()
    If entryId = "" Then
        If mail.entryId <> "" Then
            entryId = mail.entryId
        End If
    End If
End Sub

Public Sub SaveParent(cv As String)
    Dim i As Long
    'Find the corresponding conversationROOT and save the mail in that class
    For i = InspectorHandlers.Count To 1 Step -1
        If Not InspectorHandlers(i) Is Nothing Then
            'If UCase$(InspectorHandlers(i).ConversationROOT) = UCase$(CV) Then
            If InspectorHandlers(i).ConversationROOT = cv Then
                If LogEnabled Then LogToFile "SaveParent: Key: " & InspectorKey & ", Target ConversationROOT: " & InspectorHandlers(i).ConversationROOT & ":" & cv
                InspectorHandlers(i).SaveMail
                Exit For
            End If
        End If
    Next i
End Sub

Public Sub SaveMail()
    If Not mail Is Nothing Then
        On Error Resume Next
        mail.Save
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "SaveMail: Key: " & InspectorKey & ", ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        Else
            If LogEnabled Then LogToFile "SaveMail: Key: " & InspectorKey & ", Saving: " & mail.Subject & ", EntryID=" & mail.entryId
        End If
        On Error GoTo 0
    End If
End Sub

Public Sub WmEndSessionSaveDraft()
    On Error Resume Next
   'If Len(Trim$(mail.Subject)) = 0 And Len(mail.Body) < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
    If Len(Trim$(mail.Subject)) = 0 And mail.Size < emptyDraftSize And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
        If LogEnabled Then LogToFile "WmEndSessionSaveDraft: Saving Opened Draft: Key: " & InspectorKey & ": Skip, Becouse Draft is empty."
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0
    If mWmIsDraftSaved Then
        Exit Sub
    End If
    If mIsDraft Then
        If Not mIsDeleted Then
            If RememberMsgsEnabled Then
                If EnableOpenedCategorization Then
                    MarkAsEDIT
                End If
                If LogEnabled Then LogToFile "WmEndSessionSaveDraft: Saving Opened Draft: Key: " & InspectorKey
                SaveMail
                On Error Resume Next
                If mail.entryId <> "" Then If entryId = "" Then entryId = mail.entryId
                If entryId <> "" Then
                    AddOpenedMessageToDat entryId
                    mWmIsDraftSaved = True
                End If
                On Error GoTo 0
            End If
        End If
    End If
End Sub

Public Sub MarkAsEDIT()
    If Not isOpened Then Exit Sub
    ' Remove READING_CAT if exists
    RemoveCategory mail, READING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Add EDITING_CAT if not present
    AddCategory mail, EDITING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = EDITING_CAT
End Sub

Public Sub MarkAsREAD()
    If Not isOpened Then Exit Sub
    ' Remove EDITING_CAT if exists
    RemoveCategory mail, EDITING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Add READING_CAT if not present
    AddCategory mail, READING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = READING_CAT
End Sub

Public Sub RemoveAllCategories()
    If Not isOpened Then Exit Sub
    ' Remove READING_CAT if exists
    RemoveCategory mail, READING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Remove EDITING_CAT if not present
    RemoveCategory mail, EDITING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = ""
End Sub

Public Function isOpened() As Boolean
    isOpened = mIsInspOpened
End Function

