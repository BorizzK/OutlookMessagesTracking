VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "romInspectorHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===================================
' Class module: RomInspectorHandler:
'===================================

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
Public MailRecipientsCount As Integer
Public MailAttachmentsCount As Integer
Public mIsDraft As Boolean
Public mail As Outlook.mailItem
Public entryID As String
Public ConversationID As String
Public ConversationROOT As String
Public InternetID As String
'Public mInspectorHwnd As Long 'Outlook 2013+
Public mIsSended As Boolean
Public mIsDeleted As Boolean
Public mCurrentCategory As String
Private mIsInspOpened As Boolean 'True - Inspector_Activate, False - Inspector_Close
Private mInspectorType As String

Private Sub Class_Initialize()
    InspectorKey = Format(Now, "ddmmyyyyhhmmss") & Format(Int(Rnd * 100000000), "00000000")
    If LogEnabled Then LogToFile "Outlook.Inspector: Initialize: RomInspectorHandler: Key: " & InspectorKey
    mIsSended = False
    mIsDeleted = False
    ConversationROOT = ""
    mIsInspOpened = True
End Sub

Public Sub Init(ByVal Insp As Outlook.Inspector, inspType As String)
    Set Inspector = Insp
    Set mailItem = Inspector.CurrentItem
    mInspectorType = inspType
    If LogEnabled Then LogToFile "Outlook.Inspector: Init: RomInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey
End Sub

Private Sub Class_Terminate()
    If LogEnabled Then LogToFile "Outlook.Inspector: Class_Terminate: RomInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey
End Sub

Public Sub DestroyInspectorClass()
    
    If LogEnabled Then LogToFile "DestroyInspectorClass: RomInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey & ", " & Inspector.Caption
    
    Dim h As Object
    On Error Resume Next
    Set h = InspectorHandlers(InspectorKey)
    On Error GoTo 0
    If Not h Is Nothing Then
        InspectorHandlers.Remove InspectorKey
    End If

    ' OLD
    'Dim i As Long
    'RemoveOpenedMessageFromDat entryID
    'For i = InspectorHandlers.Count To 1 Step -1
    '    If InspectorHandlers(i).InspectorKey = InspectorKey Then
    '        If LogEnabled Then LogToFile "DestroyInspectorClass: RomInspectorHandler: Type: " & mInspectorType & ", Key: " & InspectorKey & ", " & Inspector.Caption
    '        InspectorHandlers.Remove i
    '        Exit For
    '    End If
    'Next i
    ' OLD
    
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
    If entryID = "" Then
        On Error Resume Next
        If mail.entryID <> "" Then
            entryID = mail.entryID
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

         'Dim mail As Outlook.MailItem 'Defined Globally in Class
        Dim prop As Outlook.UserProperty
        Dim parts() As String, outCats As String, i As Long
        
        Set mail = Inspector.CurrentItem
        If mail Is Nothing Then
            Exit Sub
        End If

        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: " & mInspectorType & ": Begin: Key: " & InspectorKey & ", " & Inspector.Caption
        'If LogEnabled Then LogToFile "Inspector_Activate: Hwnd=" & CStr(mInspectorHwnd) 'Outlook 2013+
        
        entryID = mail.entryID
        ConversationID = mail.ConversationIndex
        Dim convRoot As String
        InternetID = GetInternetID(mail)
        'mInspectorHwnd = Inspector.Hwnd 'Outlook 2013+

        mIsDraft = False

        ' --- Determine editing or reading mode ---
        If mail.Sent = False Then '2 'If Mail.MessageClass = "IPM.Note.Draft" Then 'NOT WORKING
            ' Editing mode: Draft: new / reply / forward / draft
            
            mIsDraft = True

            'MailItem.UserProperties.Add "TrackingTag", olText, True
            'MailItem.UserProperties("TrackingTag").value = InspectorKey

            If LogEnabled Then
                LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: " & mail.MessageClass & ": " & Inspector.Caption
                LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: entryID: " & entryID
                LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: ConversationID: " & ConversationID
                LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: InternetID: " & InternetID
            End If

            convRoot = GetConversationRoot(mail)
            If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: ConversationROOT: " & convRoot

            '..............................................................................................................................................................................

                'Remembering opened messages subsystem
                ' --- First Save by EntryID ---
                    If Len(Trim$(mail.entryID)) > 0 Then
                        entryID = mail.entryID
                        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: entryID: " & entryID
                        If RememberMsgsEnabled Then
                            If entryID <> "" Then
                                AddOpenedMessageToDat entryID
                            End If
                        End If
                    Else
                        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Editing mode: entryID Unknown"
                    End If
                'Remembering opened messages subsystem

            '..............................................................................................................................................................................
        
        Else '2
            ' Reading mode: already sent/received message

            mIsDraft = False

            If LogEnabled Then
                LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: " & mail.MessageClass & ": " & Inspector.Caption
                LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: entryID: " & entryID
                LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: ConversationID: " & ConversationID
                LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: InternetID: " & InternetID
            End If

            convRoot = GetConversationRoot(mail)
            If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: ConversationROOT: " & convRoot

            '..............................................................................................................................................................................

                'Remembering opened messages subsystem
                ' --- First Save by EntryID ---
                    If Len(Trim$(mail.entryID)) > 0 Then
                        entryID = mail.entryID
                        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: entryID: " & entryID
                        If RememberMsgsEnabled Then
                            If entryID <> "" Then
                                AddOpenedMessageToDat entryID
                            End If
                        End If
                    Else
                        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Reading mode: entryID Unknown"
                    End If
                'Remembering opened messages subsystem
            
            '..............................................................................................................................................................................
        
        End If '2

        If LogEnabled Then LogToFile "Inspector_Activate: " & mInspectorType & ": Is Draft: " & mIsDraft

        '..............................................................................................................................................................................
        
        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Activate: " & mInspectorType & ": End: Key: " & InspectorKey & ", " & Inspector.Caption
        
    End If '1

End Sub

' --- On Inspector close ---
Private Sub Inspector_Close()
   
   If TypeOf Inspector.CurrentItem Is Outlook.mailItem Then
    
        mIsInspOpened = False
        
        'Dim mail As Outlook.MailItem 'Defined Globally in Class
        Dim prop As Outlook.UserProperty
        Dim parts() As String, outCats As String, i As Long
        Set mail = Inspector.CurrentItem
        
        If LogEnabled Then
            LogToFile "Outlook.Inspector: Inspector_Close: " & mInspectorType & ": Begin: Key: " & InspectorKey & ", " & Inspector.Caption
        End If
    
         'Block 0
        If Not mIsDeleted Then
            If Not mIsSended Then
                Dim exists As Outlook.mailItem
                On Error Resume Next
                If entryID = "" Then If Not mail Is Nothing Then entryID = mail.entryID
                If entryID <> "" Then
                    Set exists = Application.Session.GetItemFromID(entryID)
                    If exists Is Nothing Then
                        mIsDeleted = True
                        If LogEnabled Then LogToFile "Outlook.Inspector: Inspector_Close: " & mInspectorType & ": Was Deleted: " & Inspector.Caption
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
            If entryID = "" Then If Not mail Is Nothing Then entryID = mail.entryID
            On Error GoTo 0
            If entryID <> "" Then
                If RememberMsgsEnabled Then
                    On Error Resume Next
                    If Len(Trim$(entryID)) > 0 Then
                        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Call Remove EntryID from dat: " & entryID
                        RemoveOpenedMessageFromDat entryID
                    End If
                    On Error GoTo 0
                    If Err.Number <> 0 Then
                        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Error block 1: " & Err.Number & " - " & Err.Description
                        Err.Clear
                    End If
                End If
            Else
                If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": entryID Unknown: " & Inspector.Caption
                'DestroyInspectorClass
                'Exit Sub
            End If
            ' --- Remove by EntryID ---
        'Remembering opened messages subsystem
         
        'Block 2
        If mIsSended Then
            If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Mail alredy SENT. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If
        If mIsDeleted Then
            If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Mail DELETED. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If
        
        'Block 3
        If mail Is Nothing Then
            LogToFile "Inspector_Close: " & mInspectorType & ": Current Mail Item is EMPTY [3]. Terminating: " & Inspector.Caption
            DestroyInspectorClass
            Exit Sub
        End If

        '..............................................................................................................................................................................
        
        'Block 4 'Need to rewrite
        If Not mDraftsToDelete Is Nothing Then
        End If

        'Block 5
         If mCurrentCategory <> "" Then
             RemoveCategory mail, mCurrentCategory 'HasCategory and RemoveCategory defined in Globals
             On Error Resume Next
             mail.Save
             On Error GoTo 0
         End If

        'Block 6

        'Block 7
        On Error Resume Next
        Dim doDelete As Boolean
        Dim doSave As Boolean
        If mIsDraft Then
            'Drafts control
                Dim isEdited As Boolean
                isEdited = False
                If LogEnabled Then
                    LogToFile "Inspector_Close: " & mInspectorType & ": Checking Draft: " & entryID
                    Dim bodyClean As String
                    bodyClean = Replace(mail.Body, vbCr, "")
                    bodyClean = Replace(bodyClean, vbLf, "")
                    bodyClean = Trim$(bodyClean)
                    LogToFile "Draft Debug: SubjectLen=" & Len(mail.Subject) & _
                              ", BodyLen=" & Len(mail.Body) & ", bodyClean=" & Len(bodyClean) & _
                              ", Recipients=" & mail.Recipients.Count & _
                              ", Attachments=" & mail.Attachments.Count
                End If
                If Len(Trim$(mail.Subject)) = 0 And Len(mail.Body) < 2 And mail.Recipients.Count = 0 And mail.Attachments.Count = 0 Then
                    If mDraftsToDelete Is Nothing Then Set mDraftsToDelete = New Collection
                    If Not mail Is Nothing Then
                        mDraftsToDelete.Add mail
                        If Err.Number <> 0 Then
                            If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Add Empty Draft to Deletion queue ERROR: " & Err.Number & " - " & Err.Description
                            Err.Clear
                        Else
                            If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Add Empty Draft to Deletion queue: " & entryID
                        End If
                    Else
                        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Cannot add Empty Draft to Deletion queue because it has already been deleted"
                    End If
                Else
                    If Len(Trim$(mail.Subject)) <> MailSubjectLen Then isEdited = True
                    If Len(Trim$(mail.Body)) <> MailBodyLen Then isEdited = True
                    If mail.Recipients.Count <> MailRecipientsCount Then isEdited = True
                    If mail.Attachments.Count <> MailAttachmentsCount Then isEdited = True
                    If isEdited Then
                        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Draft have changes: " & entryID
                    Else
                        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": Draft not have changes: " & entryID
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

        '..............................................................................................................................................................................

        If LogEnabled Then LogToFile "Inspector_Close: " & mInspectorType & ": End: Key: " & InspectorKey & ", " & Inspector.Caption
        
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
    
    If entryID = "" Then
        
        '#1 Get entryID from mail, becouse mail have entryID after save (not after send)
        If mail.entryID <> "" Then
            entryID = mail.entryID
            If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": EntryID set [mail]: " & entryID
            If entryID = eid Then
                If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: Already set same EntryID: " & entryID
            Else
                If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": ERROR: entryID already set, but [eid] is diff: " & entryID & " >> " & eid
            End If
        Else
            If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": EntryID set [eid]: " & entryID
            entryID = eid
        End If
        
        '#2
        If mIsInspOpened Then
            If RememberMsgsEnabled Then
                AddOpenedMessageToDat entryID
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
    
    ElseIf entryID = eid Then
        
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: Already set same EntryID: " & entryID
    
    Else
        
        If LogEnabled Then LogToFile "OnEntryIDReady: Key: " & InspectorKey & ": WARNING: entryID already set, but [eid] is diff: " & entryID & " >> " & eid
    
    End If

End Sub

Public Sub SetEntryID()
    If entryID = "" Then
        If mail.entryID <> "" Then
            entryID = mail.entryID
        End If
    End If
End Sub

Public Sub SaveParent(CV As String)
    Dim i As Long
    'Find the corresponding conversationROOT and save the mail in that class
    For i = InspectorHandlers.Count To 1 Step -1
        If Not InspectorHandlers(i) Is Nothing Then
            'If UCase$(InspectorHandlers(i).ConversationROOT) = UCase$(CV) Then
            If InspectorHandlers(i).ConversationROOT = CV Then
                If LogEnabled Then LogToFile "SaveParent: Key: " & InspectorKey & ", Target ConversationROOT: " & InspectorHandlers(i).ConversationROOT & ":" & CV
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
            If LogEnabled Then LogToFile "SaveMail: Key: " & InspectorKey & ", Saving: " & mail.Subject & ", EntryID=" & mail.entryID
        End If
        On Error GoTo 0
    End If
End Sub

Public Sub MarkAsEDIT()
    If Not IsOpened Then Exit Sub
    ' Remove READING_CAT if exists
    RemoveCategory mail, READING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Add EDITING_CAT if not present
    AddCategory mail, EDITING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = EDITING_CAT
End Sub

Public Sub MarkAsREAD()
    If Not IsOpened Then Exit Sub
    ' Remove EDITING_CAT if exists
    RemoveCategory mail, EDITING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Add READING_CAT if not present
    AddCategory mail, READING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = READING_CAT
End Sub

Public Sub RemoveAllCategories()
    If Not IsOpened Then Exit Sub
    ' Remove READING_CAT if exists
    RemoveCategory mail, READING_CAT 'HasCategory and RemoveCategory defined in Globals
    ' Remove EDITING_CAT if not present
    RemoveCategory mail, EDITING_CAT 'HasCategory and AddCategory defined in Globals
    mCurrentCategory = ""
End Sub

Public Function IsOpened() As Boolean
    IsOpened = mIsInspOpened
End Function

