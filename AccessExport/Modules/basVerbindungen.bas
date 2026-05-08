Attribute VB_Name = "basVerbindungen"
' Module     : basVerbindungen
' Description:
' Procedures : objConn() As ADODB.Connection
'              ConnectionPruefen()
'              ServerVerbinden() As Boolean
'              ServerVerbunden() As Boolean
'              TabellenVerknuepfen()
'              Test3()
'              Test()
'              Test2()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Const gcSQLServer = 2000
Public Const gcfMaStRKonsolenausgabe As Boolean = False
Public gcnnCon As ADODB.Connection
Private mstrVerbindungszeichenfolge As String
Private mstrVerbindungszeichenfolgeStage As String
Private mstrVerbindungszeichenfolgeAuswertungen As String

Public Function objConn() As ADODB.Connection
    ' Comments:
    ' Params  :
    ' Returns : ADODB.Connection
    ' Modified:

    On Error GoTo PROC_ERR

    If gcnnCon Is Nothing Then
        ServerVerbinden
    End If

    Set objConn = gcnnCon

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.objConn"
    Resume PROC_EXIT

End Function

Public Sub ConnectionPruefen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    If ServerVerbunden = False Then
        ServerVerbinden
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.ConnectionPruefen"
    Resume PROC_EXIT

End Sub

Function ServerVerbinden() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:
    Dim db As DAO.Database, rsDaten As DAO.Recordset
    
    On Error GoTo PROC_ERR
    
    Set db = CurrentDb
    Set rsDaten = db.OpenRecordset("SELECT * FROM tblVerbindungszeichenfolgen WHERE Aktiv = true")

    Set gcnnCon = New ADODB.Connection
    
    gcnnCon.ConnectionString = rsDaten!ConnectionString

    GoTo Weiter
    
    If gcSQLServer = 1000 Then
        gcnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=(local);" & "Database=Einspeiser;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"
    ElseIf gcSQLServer = 1500 Then
        gcnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=(local);" & "Database=EinspeiserTest;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"
    ElseIf gcSQLServer = 1600 Then
        gcnnCon.ConnectionString = "Provider=SQLOLEDB.1;Password=chopin;Persist Security Info=True;User ID=AdmBG;Initial Catalog=EinspeiserTest;Data Source=DESKTOP-5KTVNEJ"
    ElseIf gcSQLServer = 2000 Then
        gcnnCon.ConnectionString = "Provider='sqloledb';Data Source='10.153.82.35, 6201';" & "Initial Catalog='Einspeiser';Integrated Security='SSPI';"
    ElseIf gcSQLServer = 2500 Then
        gcnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=10.153.82.26, 6201;" & "Database=Einspeiser;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"
    ElseIf gcSQLServer = 3000 Then
        gcnnCon.ConnectionString = "Provider='sqloledb';Data Source='10.153.82.34, 6201';" & "Initial Catalog='Einspeiser';Integrated Security='SSPI';"
    ElseIf gcSQLServer = 3500 Then
        gcnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=10.153.82.16, 6201;" & "Database=Einspeiser;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"
    ElseIf gcSQLServer = 4000 Then
        gcnnCon.ConnectionString = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=Einspeiser;Data Source=DESKTOP-V8RJ8KC"
    End If

Weiter:
    gcnnCon.CursorLocation = adUseClient 'wichtig für Recordsets in Listenfeldern!
    gcnnCon.Mode = adModeReadWrite
    gcnnCon.Open
    gcnnCon.CommandTimeout = 0

    ServerVerbinden = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.ServerVerbinden"
    Resume PROC_EXIT

End Function

Function ServerVerbunden() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    If gcnnCon Is Nothing Then
        ServerVerbunden = False
    Else
        ServerVerbunden = True
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.ServerVerbunden"
    Resume PROC_EXIT

End Function

Sub PropertiesTest()
    Dim intIndex As Integer
    
    With objConn.Properties
        For intIndex = 0 To .count - 1
            Debug.Print "Index: " & intIndex & "; " & .Item(intIndex).Name & "; " & .Item(intIndex).value
        Next
    End With

End Sub

Public Sub EinstellungenDbUndServer()
    
    Dim db As DAO.Database, rsDaten As New ADODB.Recordset 'As DAO.Recordset
    Dim sSchema As String, sTabelle As String, sTableName As String
    Dim iBar As Integer, i As Integer
    
    ' Comments:
    ' Params  :
    ' Modified:

'    SELECT
'        *
'    From
'        adm.vwTabelleninfos
'    WHERE
'        Sch NOT IN (
'                       'bi', 'adm', 'xsap', 'dw'
'                   )
'        AND Tbl NOT IN (
'                           '__EFMigrationsHistory', 'sysdiagrams', 'TmpQMNUM', 'TmpWerte',
'                           'Audits', 'DatabaseLog', 'dtproperties', 'Nums', 'Ribbons', 'Skripte'
'                       )
'    Order BY
'        Sch,
'        Tbl;

    '    On Error GoTo PROC_ERR

    On Error GoTo PROC_ERR
        
    mstrVerbindungszeichenfolge = Standardverbindungszeichenfolge
    '    mstrVerbindungszeichenfolge = Replace(mstrVerbindungszeichenfolge, "Einspeiser", "EinspeiserStage")
    '    mstrVerbindungszeichenfolge = Replace(mstrVerbindungszeichenfolge, "Einspeiser", "EinspeiserAuswertungen")

    '    On Error Resume Next
    
    Set db = CurrentDb
    'Set rsDaten = DB.OpenRecordset("SELECT * FROM tblVerknuepfungsTabellen")
    Set rsDaten = objConn.Execute("SELECT sma.name AS [Schema], alo.name AS [TabelleView] FROM sys.all_objects alo " _
                                + "JOIN sys.schemas sma ON alo.schema_id = sma.schema_id WHERE alo.type = 'U' AND sma.name <> 'sys' " _
                                + "ORDER BY sma.name, alo.name")
    
    i = 1
    
    DoCmd.OpenForm "frmProgressBar"
    Forms("frmProgressBar").Caption = "Verknüpfe Tabelle ..."
    Call Forms("frmProgressBar").SetProgress(0)
    
    rsDaten.MoveLast
    rsDaten.MoveFirst
    
    On Error GoTo PROC_CON_ERR
    
    Do While Not rsDaten.EOF
        Forms("frmProgressBar").Caption = "Verknüpfe Tabelle ... " & rsDaten!Schema & "." & rsDaten!TabelleView
        Call Forms("frmProgressBar").SetProgress(Format(100 / CLng(rsDaten.RecordCount) * i, "#,#0.0"))
        If Nz(rsDaten!Schema, "") = "dbo" Or Nz(rsDaten!Schema, "") = "" Then
            sTableName = rsDaten!TabelleView
        Else
            sTableName = rsDaten!Schema & "_" & rsDaten!TabelleView
        End If
        TabelleVerknuepfen sTableName, rsDaten!Schema & "." & rsDaten!TabelleView, mstrVerbindungszeichenfolge
        i = i + 1
        rsDaten.MoveNext
    Loop
    
    'ServernameEintragen
    'DoCmd.Close acForm, "frmProgressBar"
    Forms("frmProgressBar")!cmdOK.Visible = True
    
PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.TabellenVerknuepfen"
    Resume PROC_EXIT
    
PROC_CON_ERR:
    Forms("frmProgressBar")!txtMeldungen.value = Forms("frmProgressBar")!txtMeldungen.value & Err.Description & vbCrLf & vbCrLf
    Resume Next

End Sub

Sub ServernameEintragen()
    ' Comments:
    ' Params  :
    ' Modified:
    
    Dim strServername As String
    Dim db As DAO.Database, rsDaten As DAO.Recordset

    On Error GoTo PROC_ERR
    
    Set db = CurrentDb
    Set rsDaten = db.OpenRecordset("SELECT * FROM tblVerbindungszeichenfolgen WHERE Aktiv = true")

    strServername = rsDaten!SQLServer

    If gcSQLServer = 1000 Then
        strServername = "(local)"
    ElseIf gcSQLServer = 1500 Then
        strServername = "(local)"
    ElseIf gcSQLServer = 2000 Then
        strServername = "10.153.82.35, 6201"
    ElseIf gcSQLServer = 3000 Then
        strServername = "10.153.82.34, 6201"
    End If
        
    objConn.Execute "UPDATE dbo.Konstanten SET Servername = '" & strServername & "' WHERE aktiv = 1"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.ServernameEintragen"
    Resume PROC_EXIT

End Sub

Sub Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cnnCon As New ADODB.Connection
    Dim cmd As New ADODB.Command
    Dim Rst As New ADODB.Recordset
    Dim strOldUDT As String
    Dim strNewUDT As String
    Dim astrRyTempUDT() As String
    Dim strTempID As String
    Dim intI As Integer

    cnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=(local);" & "Database=Einspeiser;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"

    cnnCon.Open

    ' Get the UDT value.
    Set cmd.ActiveConnection = cnnCon
    cmd.CommandText = "SELECT ID, Pnt FROM dbo.Points.ToString()"
    Set Rst = cmd.Execute
    strTempID = Rst.Fields(0).value
    strOldUDT = Rst.Fields(1).value

    ' Do something with the UDT by adding i to each point.
    astrRyTempUDT = Split(strOldUDT, ",")
    intI = 3
    strNewUDT = LTrim(str(Int(astrRyTempUDT(0)) + intI)) + "," + LTrim(str(Int(astrRyTempUDT(1)) + intI))

    ' Insert the new value back into the database.
    cmd.CommandText = "UPDATE dbo.Points SET Pnt = '" + strNewUDT + "' WHERE ID = '" + strTempID + "'"
    cmd.Execute

    cnnCon.Close
    Set cnnCon = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.Test"
    Resume PROC_EXIT

End Sub

Public Sub Test2()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cnnCon As New ADODB.Connection
    Dim cmd As New ADODB.Command
    Dim Rst As New ADODB.Recordset
    Dim strOldUDT As String
    Dim strNewUDT As String
    Dim astrRyTempUDT() As String
    Dim strTempID As String
    Dim intI As Integer

    cnnCon.ConnectionString = "Provider=MSOLEDBSQL;" & "Server=(local);" & "Database=AdventureWorks2008R2;" & "Integrated Security=SSPI;" & "DataTypeCompatibility=80;"

    cnnCon.Open

    ' Get the UDT value.
    Set cmd.ActiveConnection = cnnCon
    cmd.CommandText = "SELECT ID, Pnt FROM dbo.Points.ToString()"
    Set Rst = cmd.Execute
    strTempID = Rst.Fields(0).value
    strOldUDT = Rst.Fields(1).value

    ' Do something with the UDT by adding i to each point.
    astrRyTempUDT = Split(strOldUDT, ",")
    intI = 3
    strNewUDT = LTrim(str(Int(astrRyTempUDT(0)) + intI)) + "," + LTrim(str(Int(astrRyTempUDT(1)) + intI))

    ' Insert the new value back into the database.
    cmd.CommandText = "UPDATE dbo.Points SET Pnt = '" + strNewUDT + "' WHERE ID = '" + strTempID + "'"
    cmd.Execute

    cnnCon.Close
    Set cnnCon = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVerbindungen.Test2"
    Resume PROC_EXIT

End Sub

