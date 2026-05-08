Attribute VB_Name = "basToolsFilescanner"
' Module     : basToolsFilescanner
' Description:
' Procedures : OpenDocument(DocumentFile As String)
'              Quote(InString As String) As String
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Declare PtrSafe Sub FindClose Lib "kernel32" (ByVal hFindFile As Long)
Public Declare PtrSafe Function FindFirstFileA Lib "kernel32" (ByVal lpFileName As String, lpFindFileData As gtypWIN32_FIND_DATA) As Long
Public Declare PtrSafe Function FindNextFileA Lib "kernel32" (ByVal hFindFile As Long, lpFindFileData As gtypWIN32_FIND_DATA) As Long
Public Declare PtrSafe Function FileTimeToSystemTime Lib "kernel32" (lpFileTime As gtypFileTime, lpSystemTime As gtypSYSTEMTIME) As Long
Public Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Type gtypFileTime
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Public Type gtypWIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime As gtypFileTime
    ftLastAccessTime As gtypFileTime
    ftLastWriteTime As gtypFileTime
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName As String * 260
    cAlternate As String * 14
End Type

Type gtypSYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Public Sub OpenDocument(DocumentFile As String)
    ' Comments:
    ' Params  : DocumentFile
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngRet As Long

    If Len(DocumentFile) > 0 Then
        lngRet = ShellExecute(Application.hWndAccessApp, "open", DocumentFile, vbNullChar, "", 1)
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFilescanner.OpenDocument"
    Resume PROC_EXIT

End Sub

Public Function Quote(InString As String) As String
    ' Comments:
    ' Params  : InString
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Quote = "'" + Replace(InString, "'", "''") + "'"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFilescanner.Quote"
    Resume PROC_EXIT

End Function

