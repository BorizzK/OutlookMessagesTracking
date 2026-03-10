Attribute VB_Name = "frmSettingsCode"
'=========================
' Module: frmSettingsCode
'=========================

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

Sub ShowSettingsForm()
    If LogEnabled Then LogToFile "Form: Message Tracking Settings: Opened"
    With frmSettings
        .Caption = "Message Tracking Settings - v" & omtsVersion
        .chkTrackingEnabled.value = TrackingEnabled
        .chkRememberMsgsEnabled.value = RememberMsgsEnabled
        .chkLogEnabled.value = LogEnabled
        .chkDebugEnabled.value = DebugEnabled
        .chkForwardFirstOpenedAt.value = ForwardFirstOpenedAt
        .chkForwardOpenedAt.value = ForwardOpenedAt
        .chkForwardClosedAt.value = ForwardClosedAt
        .chkEnableOpenedCategorization.value = EnableOpenedCategorization
        .chkEnableProcessingInForeignMailbox.value = EnableProcessingInForeignMailbox
        .chkDraftsTrackingEnabled.value = DraftsTrackingEnabled
        .chkSavedDraftsTrackingEnabled.value = SavedDraftsTrackingEnabled
        .fldMaxLogSize.text = CStr(maxLogSize)
        .fldMaxLogCount.text = CStr(maxLogCount)
        .fldLogRotateInterval.text = CStr(LogRotateCheckInterval)
        If TrackingEnabled Then
            .chkEnableOpenedCategorization.Enabled = True
            .chkEnableOpenedCategorization.BackColor = vbWhite
            .chkDraftsTrackingEnabled.Enabled = True
            .chkDraftsTrackingEnabled.BackColor = vbWhite
            .chkSavedDraftsTrackingEnabled.Enabled = True
            .chkSavedDraftsTrackingEnabled.BackColor = vbWhite
        Else
            .chkEnableOpenedCategorization.Enabled = False
            .chkEnableOpenedCategorization.BackColor = .BackColor
            .chkDraftsTrackingEnabled.Enabled = False
            .chkDraftsTrackingEnabled.BackColor = .BackColor
            .chkSavedDraftsTrackingEnabled.Enabled = False
            .chkSavedDraftsTrackingEnabled.BackColor = .BackColor
        End If
        If LogEnabled Then
            .fldMaxLogSize.Enabled = True
            .fldMaxLogSize.BackColor = vbWhite
            .fldMaxLogCount.Enabled = True
            .fldMaxLogCount.BackColor = vbWhite
            .fldLogRotateInterval.Enabled = True
            .fldLogRotateInterval.BackColor = vbWhite
        Else
            .fldMaxLogSize.Enabled = False
            .fldMaxLogSize.BackColor = .BackColor
            .fldMaxLogCount.Enabled = False
            .fldMaxLogCount.BackColor = .BackColor
            .fldLogRotateInterval.Enabled = False
            .fldLogRotateInterval.BackColor = .BackColor
        End If
        .Show
    End With
End Sub

Sub AddSettingsButtonExplorer()
    Dim cb As Office.CommandBar
    Dim ctrl As Office.CommandBarControl

    If Application.Explorers.Count = 0 Then Exit Sub

    On Error Resume Next
    Set cb = Application.ActiveExplorer.CommandBars("Standard") ' Standard toolbar
    If Err.Number <> 0 Then Exit Sub
    On Error GoTo 0

    If LogEnabled Then LogToFile "Button: Message Tracking Settings: Created"

    On Error Resume Next
    Set ctrl = cb.FindControl(tag:="SettingsButton")
    On Error GoTo 0

    If ctrl Is Nothing Then
        On Error Resume Next
        Set ctrl = cb.Controls.Add(Type:=1, Temporary:=True) ' msoControlButton
        ctrl.Style = msoButtonCaption
        If Err.Number <> 0 Then Exit Sub
        On Error GoTo 0
        With ctrl
            .Caption = "Message Tracking Settings"
            .tag = "SettingsButton"
            .OnAction = "ShowSettingsForm"
            .Visible = True
            ' Add picture
            '.Style = 1 ' msoButtonIconAndCaption
            .FaceId = 71 ' Icon
        End With
    End If
End Sub



