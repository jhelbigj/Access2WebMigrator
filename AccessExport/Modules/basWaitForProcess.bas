Attribute VB_Name = "basWaitForProcess"
' Module     : basWaitForProcess
' Description:
' Procedures : RunApplication(stCmdLine As String)
'              RunApplicationTest()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private Declare PtrSafe Function CreateProcess Lib "kernel32" Alias "CreateProcessA" (ByVal lpApplicationName As Long, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As mtypSTARTUPINFO, lpProcessInformation As mtypPROCESS_INFORMATION) As Long

Private Type mtypSTARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type mtypPROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessID As Long
    dwThreadID As Long
End Type

Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Private Const mclngNORMAL_PRIORITY_CLASS As Long = &H20
Private Const mclngWAIT_TIMEOUT          As Long = &H102

Public Sub RunApplication(stCmdLine As String)
    ' Comments:
    ' Params  : stCmdLine
    ' Modified:

    On Error GoTo PROC_ERR

    Dim pi As mtypPROCESS_INFORMATION
    Dim si As mtypSTARTUPINFO
    Dim intRc As Integer

    If gcfMaStRKonsolenausgabe = -1 Then
        Debug.Print stCmdLine
        Exit Sub
    End If

    ' Initialize the STARTUPINFO structure
    si.cb = Len(si)

    ' run the specified command line
    intRc = CreateProcess(0, stCmdLine, 0, 0, True, mclngNORMAL_PRIORITY_CLASS, 0, 0, si, pi)

    ' Wait for the application to finish
    Do While WaitForSingleObject(pi.hProcess, 0) = mclngWAIT_TIMEOUT
        DoEvents
    Loop

    ' close the process handle
    CloseHandle pi.hProcess

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basWaitForProcess.RunApplication"
    Resume PROC_EXIT

End Sub

Sub RunApplicationTest()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strStLine As String
    Dim rs As DAO.Recordset2

    ' run this command line
    RunApplication "cmd.exe /c d: & cd \ & dir /s /b > d:\test_out.txt"

    ' import..
    CurrentDb.Execute "DELETE * FROM tblHardDrive"
    Set rs = CurrentDb().OpenRecordset("tblHardDrive")

    Open "d:\test_out.txt" For Input Access Read As #1

    While (Not (EOF(1)))
        Line Input #1, strStLine
        rs.AddNew
        rs!FileName = strStLine
        rs.Update
    Wend

    Close #1
    rs.Close
    Set rs = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basWaitForProcess.RunApplicationTest"
    Resume PROC_EXIT

End Sub

