VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSettings 
   Caption         =   "Message Tracking Settings"
   ClientHeight    =   6720
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5355
   OleObjectBlob   =   "frmSettings.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'===================
' Form: frmSettings
'===================

Option Explicit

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

Private Sub chkTrackingEnabled_Click()
    If TrackingEnabled <> chkTrackingEnabled.value Then
        TrackingEnabled = chkTrackingEnabled.value
        If LogEnabled Then LogToFile "Form: chkTrackingEnabled checkbox changed: " & TrackingEnabled
        UpdateTrackSettingsFields
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkRememberMsgsEnabled_Click()
    If RememberMsgsEnabled <> chkRememberMsgsEnabled.value Then
        RememberMsgsEnabled = chkRememberMsgsEnabled.value
        If LogEnabled Then LogToFile "Form: chkRememberMsgsEnabled checkbox changed: " & RememberMsgsEnabled
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkLogEnabled_Click()
    If LogEnabled <> chkLogEnabled.value Then
        If LogEnabled Then LogToFile "Form: chkLogEnabled checkbox changed: " & chkLogEnabled.value
        If Not chkLogEnabled.value Then If LogEnabled Then LogToFile "Logging Disabled."
        If chkLogEnabled.value Then
            If Not LogEnabled Then
                LogToFile mApplicationHeaderString 'Defined in Globals
                LogToFile "Logging Enabled."
            End If
        End If
        LogEnabled = chkLogEnabled.value
        UpdateLogSettingsFields
     End If
End Sub

Private Sub chkDebugEnabled_Click()
    If DebugEnabled <> chkDebugEnabled.value Then
        DebugEnabled = chkDebugEnabled.value
        If LogEnabled Then LogToFile "Form: chkDebugEnabled checkbox changed: " & DebugEnabled
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkForwardFirstOpenedAt_Click()
    If ForwardFirstOpenedAt <> chkForwardFirstOpenedAt.value Then
        ForwardFirstOpenedAt = chkForwardFirstOpenedAt.value
        If LogEnabled Then LogToFile "Form: chkForwardFirstOpenedAt checkbox changed: " & ForwardFirstOpenedAt
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkForwardOpenedAt_Click()
    If ForwardOpenedAt <> chkForwardOpenedAt.value Then
        ForwardOpenedAt = chkForwardOpenedAt.value
        If LogEnabled Then LogToFile "Form: chkForwardOpenedAt checkbox changed: " & ForwardOpenedAt
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkForwardClosedAt_Click()
    If ForwardClosedAt <> chkForwardClosedAt.value Then
        ForwardClosedAt = chkForwardClosedAt.value
        If LogEnabled Then LogToFile "Form: chkForwardClosedAt checkbox changed: " & ForwardClosedAt
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkEnableOpenedCategorization_Click()
    If EnableOpenedCategorization <> chkEnableOpenedCategorization.value Then
        EnableOpenedCategorization = chkEnableOpenedCategorization.value
        If LogEnabled Then LogToFile "Form: chkEnableOpenedCategorization checkbox changed: " & EnableOpenedCategorization
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkEnableProcessingInForeignMailbox_Click()
    If EnableProcessingInForeignMailbox <> chkEnableProcessingInForeignMailbox.value Then
        EnableProcessingInForeignMailbox = chkEnableProcessingInForeignMailbox.value
        If LogEnabled Then LogToFile "Form: chkEnableProcessingInForeignMailbox checkbox changed: " & EnableProcessingInForeignMailbox
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkDraftsTrackingEnabled_Click()
    If DraftsTrackingEnabled <> chkDraftsTrackingEnabled.value Then
        DraftsTrackingEnabled = chkDraftsTrackingEnabled.value
        If LogEnabled Then LogToFile "Form: chkDraftsTrackingEnabled checkbox changed: " & DraftsTrackingEnabled
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub chkSavedDraftsTrackingEnabled_Click()
    If SavedDraftsTrackingEnabled <> chkSavedDraftsTrackingEnabled.value Then
        SavedDraftsTrackingEnabled = chkSavedDraftsTrackingEnabled.value
        If LogEnabled Then LogToFile "Form: chkSavedDraftsTrackingEnabled checkbox changed: " & SavedDraftsTrackingEnabled
        'SaveMessageTrackingSettings
    End If
End Sub

Private Sub fldMaxLogSize_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If Not (KeyAscii >= 48 And KeyAscii <= 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
    End If
End Sub

Private Sub fldMaxLogSize_Change()
    If fldMaxLogSize.text <> "" Then
        If CLng(fldMaxLogSize.text) > 10 Then
            MsgBox "Max log size cannot exceed 10 MB", vbExclamation
            fldMaxLogSize.text = "10"
        End If
        If maxLogSize <> CLng(fldMaxLogSize.text) Then
            maxLogSize = CLng(fldMaxLogSize.text)
            If LogEnabled Then LogToFile "Form: fldMaxLogSize field changed: " & maxLogSize
            'SaveMessageTrackingSettings
        End If
    End If
End Sub

Private Sub fldMaxLogCount_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If Not (KeyAscii >= 48 And KeyAscii <= 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
    End If
End Sub

Private Sub fldMaxLogCount_Change()
    If fldMaxLogCount.text <> "" Then
        If CInt(fldMaxLogCount.text) > 10 Then
            MsgBox "Max log count exceed 10 files", vbExclamation
            fldMaxLogCount.text = "10"
        End If
        If maxLogCount <> CInt(fldMaxLogCount.text) Then
            maxLogCount = CInt(fldMaxLogCount.text)
            If LogEnabled Then LogToFile "Form: fldMaxLogCount field changed: " & maxLogCount
            'SaveMessageTrackingSettings
        End If
    End If
End Sub

Private Sub fldLogRotateInterval_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If Not (KeyAscii >= 48 And KeyAscii <= 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
    End If
End Sub

Private Sub fldLogRotateInterval_Change()
    If fldLogRotateInterval.text <> "" Then
        If CInt(fldLogRotateInterval.text) > 24 Then
            MsgBox "Max log check and ritation interval exceed 24 hours", vbExclamation
            fldLogRotateInterval.text = "24"
        End If
        If LogRotateCheckInterval <> CInt(fldLogRotateInterval.text) Then
            LogRotateCheckInterval = CInt(fldLogRotateInterval.text)
            If LogEnabled Then LogToFile "Form: fldLogRotateInterval field changed: " & LogRotateCheckInterval
            'SaveMessageTrackingSettings
        End If
    End If
End Sub

Private Sub UpdateTrackSettingsFields()

        If Not TrackingEnabled Then
            EnableOpenedCategorization = False
            DraftsTrackingEnabled = False
            SavedDraftsTrackingEnabled = False
            chkEnableOpenedCategorization.value = False
            chkDraftsTrackingEnabled.value = False
            chkSavedDraftsTrackingEnabled.value = False
        End If

        If TrackingEnabled Then
            chkEnableOpenedCategorization.Enabled = True
            chkEnableOpenedCategorization.BackColor = vbWhite
            chkDraftsTrackingEnabled.Enabled = True
            chkDraftsTrackingEnabled.BackColor = vbWhite
            chkSavedDraftsTrackingEnabled.Enabled = True
            chkSavedDraftsTrackingEnabled.BackColor = vbWhite
        Else
            chkEnableOpenedCategorization.Enabled = False
            chkEnableOpenedCategorization.BackColor = Me.BackColor
            chkDraftsTrackingEnabled.Enabled = False
            chkDraftsTrackingEnabled.BackColor = Me.BackColor
            chkSavedDraftsTrackingEnabled.Enabled = False
            chkSavedDraftsTrackingEnabled.BackColor = Me.BackColor
        End If
End Sub

Private Sub UpdateLogSettingsFields()
    If LogEnabled Then
        fldMaxLogSize.Enabled = True
        fldMaxLogSize.BackColor = vbWhite
        fldMaxLogCount.Enabled = True
        fldMaxLogCount.BackColor = vbWhite
        fldLogRotateInterval.Enabled = True
        fldLogRotateInterval.BackColor = vbWhite
        fldMaxLogSize.text = CStr(maxLogSize)
        fldMaxLogCount.text = CStr(maxLogCount)
        fldLogRotateInterval.text = CStr(LogRotateCheckInterval)
    Else
        fldMaxLogSize.Enabled = False
        fldMaxLogSize.BackColor = Me.BackColor
        fldMaxLogCount.Enabled = False
        fldMaxLogCount.BackColor = Me.BackColor
        fldLogRotateInterval.Enabled = False
        fldLogRotateInterval.BackColor = Me.BackColor
    End If
    'SaveMessageTrackingSettings
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If LogEnabled Then LogToFile "Form: Message Tracking Settings: Closing"
    TrackingEnabled = chkTrackingEnabled.value
    RememberMsgsEnabled = chkRememberMsgsEnabled.value
    LogEnabled = chkLogEnabled.value
    DebugEnabled = chkDebugEnabled.value
    ForwardFirstOpenedAt = chkForwardFirstOpenedAt.value
    ForwardOpenedAt = chkForwardOpenedAt.value
    ForwardClosedAt = chkForwardClosedAt.value
    EnableOpenedCategorization = chkEnableOpenedCategorization.value
    EnableProcessingInForeignMailbox = chkEnableProcessingInForeignMailbox.value
    DraftsTrackingEnabled = chkDraftsTrackingEnabled.value
    SavedDraftsTrackingEnabled = chkSavedDraftsTrackingEnabled.value
    maxLogSize = CLng(fldMaxLogSize)
    maxLogCount = CInt(fldMaxLogCount.text)
    LogRotateCheckInterval = CInt(fldLogRotateInterval.text)
    SaveMessageTrackingSettings
    If LogEnabled Then LogToFile "Form: Message Tracking Settings: Closed"
End Sub

