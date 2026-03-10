Attribute VB_Name = "modSessionHook"
' ===============================
' Module: modSessionHook
' ===============================

Option Explicit

' -------------------------------
' Windows API declarations
' -------------------------------
Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
Private Declare PtrSafe Function CallWindowProc Lib "user32" Alias "CallWindowProcW" ( _
    ByVal lpPrevWndFunc As LongPtr, _
    ByVal hWnd As LongPtr, _
    ByVal msg As LongPtr, _
    ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr) As LongPtr

' -------------------------------
' DLL handle
' -------------------------------
Private hLib As LongPtr
Private pSHLogToFile As LongPtr ' pointer to DLL function

' -------------------------------
' Initialize DLL and get function pointer
' -------------------------------
Public Sub SessionHook_Initialize()
    Dim dllPath As String
    dllPath = Environ$("APPDATA") & "\Microsoft\Outlook\SessionHook.dll"
    
    ' Load DLL
    hLib = LoadLibraryW(StrPtr(dllPath))
    If hLib = 0 Then
        LogToFile "Cannot load DLL: " & dllPath
        Exit Sub
    Else
        LogToFile "Success load DLL: [" & hLib & "]: " & dllPath
    End If
    
    ' Get pointer to LogToFile function
    pSHLogToFile = GetProcAddress(hLib, "LogToFile")
    If pSHLogToFile = 0 Then
        LogToFile "Cannot find LogToFile in DLL"
        FreeLibrary hLib
        hLib = 0
    Else
        LogToFile "Success find LogToFile in DLL: [" & pSHLogToFile & "]: " & dllPath
    End If
End Sub

' -------------------------------
' Log message via DLL
' -------------------------------
Public Sub SessionHook_Log(msg As String)
    If hLib = 0 Or pSHLogToFile = 0 Then Exit Sub
    ' Call DLL function via pointer
    CallWindowProc pSHLogToFile, StrPtr(msg), 0, 0, 0
End Sub

' -------------------------------
' Terminate DLL
' -------------------------------
Public Sub SessionHook_Terminate()
    If hLib <> 0 Then
        FreeLibrary hLib
        hLib = 0
        pSHLogToFile = 0
    End If
End Sub


