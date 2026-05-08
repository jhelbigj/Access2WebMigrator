Attribute VB_Name = "basTools"
' Module     : basTools
' Description:
' Procedures : ParameterwerteAusgeben(Cmd As ADODB.Command)
'              ISODATUM(strDatum As String) As String
'              fCmd(strCommandText As String) As ADODB.Command
'              CSQLDatum(strDatum As String) As String
'              RstC(strCommand As String) As ADODB.Recordset
'              IstFormularGeoeffnet(strFormular As String) As Boolean
'              GetUserName() As String
'              EnBWDatum_Aufruf(lngIDVertrag As Long, blnDatumEintragen As Boolean)
'              FindeOrtZuPLZ(strPLZ As String) As ADODB.Recordset
'              FindePLZZuOrt(strOrt As String) As ADODB.Recordset
'              Meldung(strText As String)
'              SQLDatum(strDatum As String) As String
'              CheckVersionsnummer(strVersionAccess As String)
'              GetUniqueidentifier() As String
'              EnBWTransferWerteRueckmeldugen(strNameBereich As String, strEintragExcel As String)
'              HyperlinkEinfuegen()
'              MailSenden(e_Mail As String)
'              DateiVerschieben(strSource As String, strDest As String)
'              DateiKopieren(strSource As String, strDest As String)
'              IstProduktiv() As Boolean
'              SetSessionContext(strkey As String, strValue As Variant)
'              SessionContextText(strkey As String) As String
'              SessionContextInt(strkey As String) As String
'              SetVar(VarName As String, AValue As Variant)
'              GetVar(VarName As String) As Variant
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'R13.21 aus Access-Programmierhandbuch
Private Declare PtrSafe Function GetUserNameA& Lib "advapi32.dll" (ByVal lpBuffer As String, nSize As Long)
Public grstOrt As ADODB.Recordset
Public grstPLZ As ADODB.Recordset
Public grstRegionalstruktur As ADODB.Recordset
Public gfBlnAOOrtBereitsEingetragen As Boolean
Public gfBlnAOPLZBereitsEingetragen As Boolean
Private mFso As FileSystemObject

Public Sub ParameterwerteAusgeben(cmd As ADODB.Command)
    ' Comments:
    ' Params  : Cmd
    ' Modified:

    On Error GoTo PROC_ERR

    Dim prm As ADODB.Parameter
    For Each prm In cmd.Parameters
        Debug.Print "Name: " & prm.Name & "; Wert: " & prm.value & "; Typ: " & prm.type
    Next

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.ParameterwerteAusgeben"
    Resume PROC_EXIT

End Sub

Public Function ISODATUM(strDatum As String) As String
    ' Comments:
    ' Params  : strDatum
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    ISODATUM = Format(strDatum, "yyyymmdd")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.ISODATUM"
    Resume PROC_EXIT

End Function

Function fCmd(strCommandText As String) As ADODB.Command
    ' Comments:
    ' Params  : strCommandText
    ' Returns : ADODB.Command
    ' Modified:

    '* BG****************************************************
    'Description:  zu Stored Procedure ein ADODB-Cmd erzeugen
    'Parameters:   strCommandText
    'API-Calls:
    'References:
    'Functions:
    'Classes:
    'Types:
    'Enums:
    'Constants:
    'Return:       ADODB.Command
    '*BG****************************************************

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command

    cmd.ActiveConnection = objConn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = strCommandText
    cmd.CommandTimeout = 0
    cmd.Parameters.Refresh

    Set fCmd = cmd

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.fCmd"
    Resume PROC_EXIT

End Function

Public Function CSQLDatum(strDatum As String) As String
    ' Comments:
    ' Params  : strDatum
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    If IsDate(strDatum) = False Then
        Exit Function
    End If

    CSQLDatum = "CONVERT(DATETIME, '" & strDatum & "', 104)"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.CSQLDatum"
    Resume PROC_EXIT

End Function

Public Function RstC(strCommand As String) As ADODB.Recordset
    ' Comments:
    ' Params  : strCommand
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Dim cmd As ADODB.Command

    Set cmd = New ADODB.Command

    cmd.ActiveConnection = objConn
    cmd.CommandText = strCommand
    cmd.CommandTimeout = 0

    Set Rst = New ADODB.Recordset
    Rst.CursorType = adOpenDynamic
    Rst.CursorLocation = adUseClient
    Set Rst = cmd.Execute

    Set RstC = Rst

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.RstC"
    Resume PROC_EXIT

End Function

Public Function IstFormularGeoeffnet(strFormular As String) As Boolean
    ' Comments:
    ' Params  : strFormular
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    IstFormularGeoeffnet = SysCmd(acSysCmdGetObjectState, acForm, strFormular) > 0

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.IstFormularGeoeffnet"
    Resume PROC_EXIT

End Function

'R13.21 aus Access-Programmierhandbuch
Public Function GetUserName() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strPuffer As String

    strPuffer = String(100, 0)
    If GetUserNameA(strPuffer, 100) > 0 Then
        GetUserName = Left(strPuffer, InStr(strPuffer, Chr(0)) - 1)
    Else
        GetUserName = ""
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.GetUserName"
    Resume PROC_EXIT

End Function

Public Sub EnBWDatum_Aufruf(lngIDVertrag As Long, blnDatumEintragen As Boolean)
    ' Comments:
    ' Params  : lngIDVertrag
    '           blnDatumEintragen
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String

    Select Case blnDatumEintragen
        Case -1
            strSQL = "EnBW.gpDatum " & lngIDVertrag & ", " & 1
        Case Else
            strSQL = "EnBW.gpDatum " & lngIDVertrag & ", " & 0
    End Select

    objConn.Execute strSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.EnBWDatum_Aufruf"
    Resume PROC_EXIT

End Sub

Public Function FindeOrtZuPLZ(strPLZ As String) As ADODB.Recordset
    ' Comments:
    ' Params  : strPLZ
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Set FindeOrtZuPLZ = RstC("EXEC dbo.gpRegionalstruktur_OrtZuPLZ @REPLZ = '" & strPLZ & "'")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.FindeOrtZuPLZ"
    Resume PROC_EXIT

End Function

Public Function FindePLZZuOrt(strOrt As String) As ADODB.Recordset
    ' Comments:
    ' Params  : strOrt
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Set cmd = fCmd("gpRegionalstruktur_PLZZuOrt")

    cmd.Parameters("@REOrt") = Nz(strOrt)

    Set FindePLZZuOrt = cmd.Execute

    Set cmd = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.FindePLZZuOrt"
    Resume PROC_EXIT

End Function

Public Sub Meldung(strText As String)
    ' Comments:
    ' Params  : strText
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox strText, vbOKOnly

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.Meldung"
    Resume PROC_EXIT

End Sub

Public Function SQLDatum(strDatum As String) As String
    ' Comments:
    ' Params  : strDatum
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    SQLDatum = "Convert(DateTime, '" & strDatum & "', 104)"

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.SQLDatum"
    Resume PROC_EXIT

End Function

Public Sub CheckVersionsnummer(strVersionAccess As String)
    ' Comments:
    ' Params  : strVersionAccess
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strVersionServer As String
    Dim Rst As ADODB.Recordset
    Dim i As Integer
    Dim sValidVersion As String

    i = 0
    Set Rst = RstC("EXEC dbo.gpGetVersionsnummer")
    
    Do While Not Rst.EOF
        If Left(strVersionAccess, 5) = Left(Rst!Versionsnummer, 5) Then i = i + 1
        sValidVersion = sValidVersion + Left(Rst!Versionsnummer, 5) + " or "
        Rst.MoveNext
    Loop
    Rst.Close
    Set Rst = Nothing
    
    sValidVersion = Left(sValidVersion, Len(sValidVersion) - 4)
    
    If i = 0 Then
        MsgBox "Sie benutzen eine veraltete Frontend-Version", vbInformation, "Aktuell ist Version " & sValidVersion & ", Sie arbeiten mit Version " & strVersionAccess
        DoCmd.Quit
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.CheckVersionsnummer"
    Resume PROC_EXIT

End Sub

Public Function GetUniqueidentifier() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Set cmd = fCmd("gpGetUniqueidentifier")
    cmd.Execute
    GetUniqueidentifier = cmd.Parameters("@NeueID")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.GetUniqueidentifier"
    Resume PROC_EXIT

End Function

Public Sub EnBWTransferWerteRueckmeldugen(strNameBereich As String, strEintragExcel As String)
    ' Comments:
    ' Params  : strNameBereich
    '           strEintragExcel
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String

    strSQL = "EXEC EnBW.gpRueckmeldungenRohdaten_Insert @IDEnBWTransfer = " & gEnBWMi.IDEnBWTransfer & ", @UniqueID = '" & gEnBWMi.UniqueID & "'"
    strSQL = strSQL & ", @NameBereich = '" & strNameBereich & "', @EintragExcel = '" & strEintragExcel & "'"

    objConn.Execute strSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.EnBWTransferWerteRueckmeldugen"
    Resume PROC_EXIT

End Sub

' Die folgenden beiden Prozeduren waren früher Makros
Public Sub HyperlinkEinfuegen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error Resume Next

    DoCmd.RunCommand acCmdInsertHyperlink

End Sub

Public Sub MailSenden(e_Mail As String)
    ' Comments:
    ' Params  : e_Mail
    ' Modified:

    On Error GoTo senden_Err

    DoCmd.SendObject , "", "", e_Mail, "", "", "", "", True, ""

senden_Exit:
    Exit Sub

senden_Err:
    MsgBox Error$
    Resume senden_Exit

End Sub

Public Sub DateiVerschieben(strSource As String, strDest As String)
    ' Comments:
    ' Params  : strSource
    '           strDest
    ' Modified:

    On Error Resume Next

    Set mFso = New FileSystemObject
    If mFso.FileExists(strDest) = False Then
        DoEvents
        mFso.MoveFile strSource, strDest
    End If
    Set mFso = Nothing

End Sub

Public Sub DateiKopieren(strSource As String, strDest As String)
    ' Comments:
    ' Params  : strSource
    '           strDest
    ' Modified:

    On Error Resume Next

    Set mFso = New FileSystemObject
    mFso.CopyFile strSource, strDest, OverWriteFiles:=True
    Set mFso = Nothing

End Sub

Public Function IstProduktiv() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    If InStr(objConn.ConnectionString, "sm03680\s1720") <> 0 Then
        IstProduktiv = True
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.IstProduktiv"
    Resume PROC_EXIT

End Function

Public Sub SetSessionContext(strkey As String, strValue As Variant)
    ' Comments:
    ' Params  : strkey
    '           strValue
    ' Modified:

    'dbo.gpSetSessionContext

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Set cmd = fCmd("gpSetSessionContext")
    cmd.Parameters("@key") = strkey
    cmd.Parameters("@value") = strValue
    cmd.Execute
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.SetSessionContext"
    Resume PROC_EXIT

End Sub

Public Function SessionContextText(strkey As String) As String
    ' Comments:
    ' Params  : strkey
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Set Rst = RstC("SELECT dbo.fnSessionContextText('" & strkey & "')")
    SessionContextText = Rst(0)
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.SessionContextText"
    Resume PROC_EXIT

End Function

Public Function SessionContextInt(strkey As String) As String
    ' Comments:
    ' Params  : strkey
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Set Rst = RstC("SELECT dbo.fnSessionContextInt('" & strkey & "')")
    SessionContextInt = Rst(0)
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.SessionContextInt"
    Resume PROC_EXIT

End Function

'Minhorst AEB2010 S. 448
Function SetVar(VarName As String, AValue As Variant)
    ' Comments:
    ' Params  : VarName
    '           AValue
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add VarName, AValue

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.SetVar"
    Resume PROC_EXIT

End Function

Function GetVar(VarName As String) As Variant
    ' Comments:
    ' Params  : VarName
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    GetVar = TempVars(VarName)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTools.GetVar"
    Resume PROC_EXIT

End Function


