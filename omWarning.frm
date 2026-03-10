VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} omWarning 
   Caption         =   "Outlook Messages Tracking System"
   ClientHeight    =   2295
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6630
   OleObjectBlob   =   "omWarning.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "omWarning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'=================
' Form: omWarning
'=================

Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
        ByVal X As Long, ByVal Y As Long, _
        ByVal cx As Long, ByVal cy As Long, _
        ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function FindWindowA Lib "user32" ( _
        ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
#Else
    Private Declare Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As Long, ByVal hWndInsertAfter As Long, _
        ByVal X As Long, ByVal Y As Long, _
        ByVal cx As Long, ByVal cy As Long, _
        ByVal wFlags As Long) As Long
    Private Declare Function FindWindowA Lib "user32" ( _
        ByVal lpClassName As String, ByVal lpWindowName As String) As Long
#End If

Private Const HWND_TOPMOST As LongPtr = -1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOSIZE As Long = &H1

Private Sub UserForm_Activate()
    Dim hWndForm As LongPtr
    ' "ufWarning" — имя заголовка формы, которое будет отображаться на окне
    Me.Label1.TextAlign = fmTextAlignCenter
    Me.Label2.TextAlign = fmTextAlignCenter
    Me.Label3.TextAlign = fmTextAlignCenter
    Me.Label4.TextAlign = fmTextAlignCenter
    Me.Label5.TextAlign = fmTextAlignCenter
    hWndForm = FindWindowA(vbNullString, Me.Caption)
    If hWndForm <> 0 Then
        SetWindowPos hWndForm, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE
    End If
End Sub



