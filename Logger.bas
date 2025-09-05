Attribute VB_Name = "Logger"
'==================
' Module: Logger
'==================

Option Explicit

' --- Parameters for rotation ---
'Public maxLogSize As Long                ' = 1 ' 1 MB for example 'Defined in Globals 'Set in Application_Startup  and Settings file / Settings form
'Public maxLogCount As Integer            ' = 10 ' Number of rotated files to keep 'Defined in Globals 'Set in Application Startup  and Settings file / Settings form
'Public LogRotateCheckInterval As Integer ' = 4 ' Hours ' Defined in Globals 'Set in Application_Startup and Settings file / Settings form
'Public lastLogRotateCheck As Date        ' Defined in Globals 'Stores the time of the last check of the log file for the need for rotation

' --- Logging to external file ---
Public Sub LogToFile(msg As String)
    
    ' --- Check rotation every lastLogRotateCheckInterval hours ---
    If LogRotateCheckInterval > 0 Then 'If 0 Log Rotation Check Disabled
        If lastLogRotateCheck = 0 Or DateDiff("h", lastLogRotateCheck, Now) >= LogRotateCheckInterval Then
            LogCheckAndRotate False
        End If
    End If

    Dim fnum As Integer
    fnum = FreeFile
    On Error Resume Next
    Open logFilePath For Append As #fnum
    Print #fnum, "[" & Format(Now, "dd.mm.yyyy,hh:nn:ss") & "]: " & msg
    Close #fnum
    If Err.Number <> 0 Then
        If LogEnabled Then Debug.Print "LogToFile: ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If

    On Error GoTo 0

End Sub

Public Sub LogCheckAndRotateTest()
    If LogEnabled Then LogToFile "LogCheckAndRotateTest: DateDiff: " & DateDiff("h", lastLogRotateCheck, Now) & ", Interval: " & LogRotateCheckInterval & ", Last check: " & lastLogRotateCheck
    If LogRotateCheckInterval > 0 Then 'If 0 Log Rotation Check Disabled
        If lastLogRotateCheck = 0 Or DateDiff("h", lastLogRotateCheck, Now) >= LogRotateCheckInterval Then
            LogCheckAndRotate False
        End If
    End If
End Sub

Public Sub LogCheckAndRotate(forced As Boolean)

    lastLogRotateCheck = Now
    
    If LogEnabled Then LogToFile "LogCheckAndRotate: Checking log file to rotation needed. Store Last check: " & DateDiff("h", lastLogRotateCheck, Now)

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' --- Check if log file exists ---
    If Not fso.FileExists(logFilePath) Then Exit Sub
    
    Dim logFile As Object
    On Error Resume Next
    Set logFile = fso.GetFile(logFilePath)
    ' --- Check file size ---
    If LogEnabled Then LogToFile "LogCheckAndRotate: Checking file: Size: " & logFile.Size & ", Size for rotation: " & (maxLogSize * 1024 * 1024) & ", Forced: " & forced
    If forced Then GoTo forcedrotation
    If logFile.Size < (maxLogSize * 1024 * 1024) Then Exit Sub ' Megabytes -> Bytes
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "LogCheckAndRotate: [logFile.Size] ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    
forcedrotation:
    ' --- Delete oldest log file if exceeds max count ---
    On Error Resume Next
    If fso.FileExists(logFilePath & "." & maxLogCount) Then
        fso.DeleteFile logFilePath & "." & maxLogCount, True
    End If
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "LogCheckAndRotate: [fso.DeleteFile] ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    
    ' --- Shift older log files ---
    Dim i As Integer
    For i = maxLogCount - 1 To 1 Step -1
        On Error Resume Next
        If fso.FileExists(logFilePath & "." & i) Then
            fso.MoveFile logFilePath & "." & i, logFilePath & "." & (i + 1)
        End If
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "LogCheckAndRotate: [fso.MoveFile] ERROR: " & Err.Number & " - " & Err.Description
            Err.Clear
        End If
       On Error GoTo 0
    Next i
    
    ' --- Rename current log file to logFilePath.1 ---
    On Error Resume Next
    If LogEnabled Then LogToFile "LogCheckAndRotate: Log File Has been rotated." 'Add text at bottom of Log File Before rotation
    'fso.MoveFile logFilePath, logFilePath & ".1"
    fso.CopyFile logFilePath, logFilePath & ".1", True
    If Err.Number <> 0 Then
        If LogEnabled Then LogToFile "LogCheckAndRotate: [fso.MoveFile logFilePath -> logFilePath.1] ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
    Else
        Dim file As Object
        Set file = fso.OpenTextFile(logFilePath, 2, True) ' ForWriting, CreateIfNotExists
        file.Write ""
        file.Close
        Set file = Nothing
        If Err.Number <> 0 Then
            If LogEnabled Then LogToFile "LogCheckAndRotate: [file.Write - > Clear.Log] ERROR: " & Err.Number & " - " & Err.Description
        Err.Clear
        End If
    End If
    If LogEnabled Then LogToFile mApplicationHeaderString 'Defined in Globals 'Set in Application Startup to omtsName & omtsVersion & omtsAuthor
    On Error GoTo 0
    
    ' --- New log file will be created automatically on next LogToFile call ---
    Set logFile = Nothing
    Set fso = Nothing
    
    lastLogRotateCheck = Now

End Sub

