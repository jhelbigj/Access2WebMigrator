Attribute VB_Name = "mdlToolsSQLServer"
' Module     : mdlToolsSQLServer
' Description:
' Procedures : VerbindungszeichenfolgeNachID(lngVerbindungszeichenfolgeID As Long) As String
'              Standardverbindungszeichenfolge() As String
'              AktiveVerbindungszeichenfolgeID() As Long
'              Test_VerbindungTesten()
'              VerbindungTesten(lngVerbindungszeichenfolgeID As Long, strVerbindungszeichenfolge As String) As Boolean
'              VerbindungHerstellen(strVerbindungszeichenfolge As String) As Long
'              LogindatenErmitteln(lngVerbindungszeichenfolgeID) As Boolean
'              Test_PTAbfrageAktualisieren()
'              AlleAbfragenAktualisieren()
'              PTAbfrageAktualisieren(strPTAbfrage As String, strVerbindungszeichenfolge As String)
'              SPAktionsabfrageOhneErgebnis_Test()
'              SPAktionsabfrageOhneErgebnis(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant)
'              Parameterliste(ByVal varParameter As Variant) As String
'              SPAktionsabfrageMitErgebnis_Test1()
'              SPAktionsabfrageMitErgebnis_Test2()
'              SPAktionsabfrageMitErgebnis(strStoredProcedure As String, strVerbindungszeichenfolge As String, bolRueckgabeInSPImplementiert As Boolean, strRueckgabeausdruck As String, ParamArray varParameter() As Variant) As Variant
'              TestSPRecordset()
'              SPRecordset(strStoredProcedure As String, strVerbindungszeichenfolge As String) As DAO.Recordset
'              TestSPRecordsetMitParameter()
'              SPRecordsetMitParameter(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant) As DAO.Recordset
'              TestSPRecordsource()
'              SPRecordsource(strStoredProcedure As String, strVerbindungszeichenfolge As String) As String
'              TestSPRecordsourceMitParameter()
'              SPRecordsourceMitParameter(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant) As String
'              TabelleVerknuepfen(strTabelleAccess As String, strTabelleSQLServer As String, strVerbindungszeichenfolge As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'###amv20131111_124500###

Public gstrBenutzername As String
Public gstrKennwort As String

Public Function VerbindungszeichenfolgeNachID(lngVerbindungszeichenfolgeID As Long) As String
    ' Comments:
    ' Params  : lngVerbindungszeichenfolgeID
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim Rst As DAO.Recordset
    Dim strTemp As String
    Dim strTreiber As String
    Dim strServer As String
    Dim strDatenbank As String
    Set dbsDb = CurrentDb
    Set Rst = dbsDb.OpenRecordset("SELECT * FROM tblVerbindungszeichenfolgen WHERE VerbindungszeichenfolgeID = " & lngVerbindungszeichenfolgeID)
    strTreiber = DLookup("Treiber", "tblTreiber", "TreiberID = " & Rst!TreiberID)
    strServer = Rst!SQLServer
    strDatenbank = Rst!Datenbank
    strTemp = "ODBC;DRIVER={" & strTreiber & "};" & "SERVER=" & strServer & ";" & "DATABASE=" & strDatenbank & ";"
    If Rst!TrustedConnection = True Then
        strTemp = strTemp & "Trusted_Connection=Yes"
    Else
        If Len(gstrBenutzername) = 0 Then
            gstrBenutzername = Nz(Rst!Benutzername, "")
        End If
        If Len(gstrKennwort) = 0 Then
            gstrKennwort = Nz(Rst!Kennwort, "")
        End If
        strTemp = strTemp & "UID=" & gstrBenutzername & ";"
        strTemp = strTemp & "PWD=" & gstrKennwort
    End If
    VerbindungszeichenfolgeNachID = strTemp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.VerbindungszeichenfolgeNachID"
    Resume PROC_EXIT

End Function

Public Function Standardverbindungszeichenfolge() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngAktivID As Long
    lngAktivID = Nz(DLookup("VerbindungszeichenfolgeID", "tblVerbindungszeichenfolgen", "Aktiv = True"), 0)
    If Not lngAktivID = 0 Then
        Standardverbindungszeichenfolge = VerbindungszeichenfolgeNachID(lngAktivID)
    Else
        MsgBox "Achtung: Es ist keine Verbindungszeichenfolge als aktiv gekennzeichnet."
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.Standardverbindungszeichenfolge"
    Resume PROC_EXIT

End Function

Public Function AktiveVerbindungszeichenfolgeID() As Long
    ' Comments:
    ' Params  :
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngAktivID As Long
    lngAktivID = Nz(DLookup("VerbindungszeichenfolgeID", "tblVerbindungszeichenfolgen", "Aktiv = True"), 0)
    If lngAktivID = 0 Then
        MsgBox "Achtung: Es ist keine Verbindungszeichenfolge als aktiv gekennzeichnet."
    End If
    AktiveVerbindungszeichenfolgeID = lngAktivID

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.AktiveVerbindungszeichenfolgeID"
    Resume PROC_EXIT

End Function

Public Sub Test_VerbindungTesten()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strVerbindungszeichenfolge As String
    Debug.Print VerbindungTesten(2, strVerbindungszeichenfolge)
    '    Debug.Print VerbindungTesten(AktiveVerbindungszeichenfolgeID, strVerbindungszeichenfolge)
    Debug.Print strVerbindungszeichenfolge

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.Test_VerbindungTesten"
    Resume PROC_EXIT

End Sub

Public Function VerbindungTesten(lngVerbindungszeichenfolgeID As Long, strVerbindungszeichenfolge As String) As Boolean
    ' Comments:
    ' Params  : lngVerbindungszeichenfolgeID
    '           strVerbindungszeichenfolge
    ' Returns : Boolean
    ' Modified:

    Dim fBolTrustedConnection As Boolean
    Dim fBolVerbindungHergestellt As Boolean
    fBolTrustedConnection = DLookup("TrustedConnection", "tblVerbindungszeichenfolgen", "VerbindungszeichenfolgeID = " & lngVerbindungszeichenfolgeID)
    If (Len(gstrBenutzername) * Len(gstrKennwort) = 0) And Not fBolTrustedConnection Then
        If LogindatenErmitteln(lngVerbindungszeichenfolgeID) = False Then
            Exit Function
        End If
    End If
    strVerbindungszeichenfolge = VerbindungszeichenfolgeNachID(lngVerbindungszeichenfolgeID)
    On Error Resume Next
    fBolVerbindungHergestellt = VerbindungHerstellen(strVerbindungszeichenfolge)
    Do While Not fBolVerbindungHergestellt
        MsgBox "Die Verbindung konnte nicht hergestellt werden."
        On Error GoTo 0
        If Not fBolTrustedConnection Then
            If LogindatenErmitteln(lngVerbindungszeichenfolgeID) = True Then
                strVerbindungszeichenfolge = VerbindungszeichenfolgeNachID(lngVerbindungszeichenfolgeID)
                fBolVerbindungHergestellt = VerbindungHerstellen(strVerbindungszeichenfolge)
            Else
                Exit Function
            End If
        Else
            Exit Function
        End If
    Loop
    VerbindungTesten = True
End Function

Public Function VerbindungHerstellen(strVerbindungszeichenfolge As String) As Long
    ' Comments:
    ' Params  : strVerbindungszeichenfolge
    ' Returns : Long
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    With qdf
        .Connect = strVerbindungszeichenfolge
        .ReturnsRecords = True
        .sql = "SELECT 1 AS Test"
        On Error Resume Next
        .OpenRecordset
        If Err.Number = 0 Then
            VerbindungHerstellen = True
        End If
        On Error GoTo 0
    End With
End Function

Public Function LogindatenErmitteln(lngVerbindungszeichenfolgeID) As Boolean
    ' Comments:
    ' Params  : lngVerbindungszeichenfolgeID
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "frmLogin", WindowMode:=acDialog, OpenArgs:=lngVerbindungszeichenfolgeID
    If IstFormularGeoeffnet("frmLogin") Then
        gstrBenutzername = Forms!frmLogin!txtBenutzername
        gstrKennwort = Forms!frmLogin!txtKennwort
        DoCmd.Close acForm, "frmLogin"
        LogindatenErmitteln = True
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.LogindatenErmitteln"
    Resume PROC_EXIT

End Function

Public Sub Test_PTAbfrageAktualisieren()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    PTAbfrageAktualisieren "ptspSELECTAlleWarengruppen", VerbindungszeichenfolgeNachID(2)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.Test_PTAbfrageAktualisieren"
    Resume PROC_EXIT

End Sub

Public Sub AlleAbfragenAktualisieren()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Set dbsDb = CurrentDb
    For Each qdf In dbsDb.QueryDefs
        If InStr(Nz(qdf.Connect, ""), "ODBC;") > 0 Then
            PTAbfrageAktualisieren qdf.Name, Standardverbindungszeichenfolge
        End If
    Next qdf

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.AlleAbfragenAktualisieren"
    Resume PROC_EXIT

End Sub

Public Sub PTAbfrageAktualisieren(strPTAbfrage As String, strVerbindungszeichenfolge As String)
    ' Comments:
    ' Params  : strPTAbfrage
    '           strVerbindungszeichenfolge
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim intStart As Integer
    Dim intEnde As Integer
    Dim strVerbindungOhnePWD As String
    intStart = InStr(1, strVerbindungszeichenfolge, ";PWD")
    If intStart > 0 Then
        strVerbindungOhnePWD = Left(strVerbindungszeichenfolge, intStart)
        intEnde = InStr(intStart + 1, strVerbindungszeichenfolge, ";")
        If Not intEnde = 0 Then
            strVerbindungOhnePWD = strVerbindungOhnePWD & Mid(strVerbindungszeichenfolge, intEnde + 1)
        End If
    Else
        strVerbindungOhnePWD = strVerbindungszeichenfolge
    End If
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.QueryDefs(strPTAbfrage)
    qdf.Connect = strVerbindungOhnePWD

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.PTAbfrageAktualisieren"
    Resume PROC_EXIT

End Sub

Public Sub SPAktionsabfrageOhneErgebnis_Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    SPAktionsabfrageOhneErgebnis "dbo.spINSERTINTOWarengruppe", Standardverbindungszeichenfolge, "Neue Warengruppe AAA"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPAktionsabfrageOhneErgebnis_Test"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur:
'CREATE PROCEDURE [dbo].[spINSERTINTOWarengruppe]
'@Warengruppe NVARCHAR(255)
'AS
'INSERT INTO tblWarengruppen(Warengruppe) VALUES(@Warengruppe);

Public Sub SPAktionsabfrageOhneErgebnis(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant)

    On Error GoTo PROC_ERR
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    '           varParameter()
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim strParameter As String
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    strParameter = Parameterliste(varParameter)
    With qdf
        .Connect = strVerbindungszeichenfolge
        .ReturnsRecords = False
        .sql = "EXEC " & strStoredProcedure & " " & strParameter
        .Execute
    End With
    Set dbsDb = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPAktionsabfrageOhneErgebnis"
    Resume PROC_EXIT

End Sub

Public Function Parameterliste(ByVal varParameter As Variant) As String
    ' Comments:
    ' Params  : varParameter
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strParameter As String
    Dim intI As Integer
    For intI = LBound(varParameter) To UBound(varParameter)
        Select Case VarType(varParameter(intI))
            Case vbString
                If varParameter(intI) = "NULL" Then
                    strParameter = strParameter & ", " & varParameter(intI)
                Else
                    strParameter = strParameter & ", '" & varParameter(intI) & "'"
                End If
            Case 0, 1
                strParameter = strParameter & ", NULL"
            Case Else
                strParameter = strParameter & ", " & Replace(CStr(varParameter(intI)), ",", ".")
        End Select
    Next intI
    If Len(strParameter) > 0 Then
        strParameter = Mid(strParameter, 3)
    End If
    Parameterliste = strParameter

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.Parameterliste"
    Resume PROC_EXIT

End Function

Public Sub SPAktionsabfrageMitErgebnis_Test1()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Debug.Print SPAktionsabfrageMitErgebnis("dbo.spINSERTINTOWarengruppeMitID", Standardverbindungszeichenfolge, True, "", "Neue Warengruppe C2")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPAktionsabfrageMitErgebnis_Test1"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur:
'CREATE PROCEDURE [dbo].[spINSERTINTOWarengruppeMitID]
'@Warengruppe NVARCHAR(255)
'AS
'INSERT INTO tblWarengruppen(Warengruppe) VALUES(@Warengruppe);
'SELECT SCOPE_IDENTITY() AS WarengruppeID;

Public Sub SPAktionsabfrageMitErgebnis_Test2()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Debug.Print SPAktionsabfrageMitErgebnis("dbo.spDELETEBankNachID", Standardverbindungszeichenfolge, False, "SELECT @@ROWCOUNT AS Geloescht", 451257)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPAktionsabfrageMitErgebnis_Test2"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur:
'CREATE PROCEDURE [dbo].[spDELETEBankNachID] (@BankID int)
'AS
'DELETE FROM tblBanken WHERE BankID = @BankID;

Public Function SPAktionsabfrageMitErgebnis(strStoredProcedure As String, strVerbindungszeichenfolge As String, bolRueckgabeInSPImplementiert As Boolean, strRueckgabeausdruck As String, ParamArray varParameter() As Variant) As Variant

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    '           bolRueckgabeInSPImplementiert
    '           strRueckgabeausdruck
    '           varParameter()
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim qdf As DAO.QueryDef
    Dim Rst As DAO.Recordset
    Dim strParameter As String
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    strParameter = Parameterliste(varParameter)
    With qdf
        .Connect = strVerbindungszeichenfolge
        .ReturnsRecords = True
        .sql = "EXEC " & strStoredProcedure & " " & strParameter
        If Not bolRueckgabeInSPImplementiert Then
            If Len(strRueckgabeausdruck) = 0 Then
                .sql = .sql & vbCrLf & "SELECT @@ROWCOUNT AS RecordsAffected;"
            Else
                .sql = .sql & vbCrLf & strRueckgabeausdruck
            End If
        End If
        Set Rst = .OpenRecordset
    End With
    SPAktionsabfrageMitErgebnis = Nz(Rst.Fields(0))
    Set dbsDb = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPAktionsabfrageMitErgebnis"
    Resume PROC_EXIT

End Function

Public Sub TestSPRecordset()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As DAO.Recordset
    Set Rst = SPRecordset("EXEC dbo.spSELECTAlleWarengruppen", Standardverbindungszeichenfolge)
    Do While Not Rst.EOF
        Debug.Print Rst!WarengruppeID
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.TestSPRecordset"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur:
'CREATE PROCEDURE [dbo].[spSELECTAlleWarengruppen]
'AS
'SET NOCOUNT ON;
'SELECT WarengruppeID, Warengruppe
'FROM tblWarengruppen ORDER BY Warengruppe;

Public Function SPRecordset(strStoredProcedure As String, strVerbindungszeichenfolge As String) As DAO.Recordset
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    ' Returns : DAO.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    With qdf
        .Connect = strVerbindungszeichenfolge
        .sql = "EXEC " & strStoredProcedure
        Set SPRecordset = .OpenRecordset
    End With
    Set dbsDb = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.SPRecordset"
    Resume PROC_EXIT

End Function

Public Sub TestSPRecordsetMitParameter()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As DAO.Recordset
    Set Rst = SPRecordsetMitParameter("EXEC dbo.spSELECTWarengruppeNachID", Standardverbindungszeichenfolge, 1)
    Do While Not Rst.EOF
        Debug.Print Rst!WarengruppeID, Rst!Warengruppe
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.TestSPRecordsetMitParameter"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur:
'ALTER PROCEDURE [dbo].[spSELECTWarengruppeNachID]
'@WarengruppeID int
'AS
'SET NOCOUNT ON;
'SELECT *
'FROM tblWarengruppen WHERE WarengruppeID = @WarengruppeID;

Public Function SPRecordsetMitParameter(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant) As DAO.Recordset
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    '           varParameter()
    ' Returns : DAO.Recordset
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim strParameter As String
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    strParameter = Parameterliste(varParameter)
    With qdf
        .Connect = strVerbindungszeichenfolge
        .sql = "EXEC " & strStoredProcedure & " " & strParameter
        Set SPRecordsetMitParameter = .OpenRecordset
        On Error GoTo 0
    End With
    Set dbsDb = Nothing
End Function

Public Sub TestSPRecordsource()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim Rst As DAO.Recordset
    Dim strRecordSource As String
    Set dbsDb = CurrentDb
    strRecordSource = SPRecordsource("dbo.spSELECTAlleWarengruppen", Standardverbindungszeichenfolge)
    Set Rst = dbsDb.OpenRecordset(strRecordSource)
    Do While Not Rst.EOF
        Debug.Print Rst.Fields(0)
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.TestSPRecordsource"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur: siehe oben

Public Function SPRecordsource(strStoredProcedure As String, strVerbindungszeichenfolge As String) As String
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    ' Returns : String
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim strPassThrough As String
    strPassThrough = "pt" & strStoredProcedure
    strPassThrough = Replace(strPassThrough, ".", "_")
    Set dbsDb = CurrentDb
    On Error Resume Next
    dbsDb.QueryDefs.Delete strPassThrough
    On Error GoTo 0
    Set qdf = dbsDb.CreateQueryDef(strPassThrough)
    With qdf
        .Connect = strVerbindungszeichenfolge
        .sql = "EXEC " & strStoredProcedure
    End With
    Set dbsDb = Nothing
    SPRecordsource = strPassThrough
End Function

Public Sub TestSPRecordsourceMitParameter()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dbsDb As DAO.Database
    Dim Rst As DAO.Recordset
    Dim strRecordSource As String
    Set dbsDb = CurrentDb
    strRecordSource = SPRecordsourceMitParameter("dbo.spSELECTWarengruppeNachID", Standardverbindungszeichenfolge, 1)
    Set Rst = dbsDb.OpenRecordset(strRecordSource)
    Do While Not Rst.EOF
        Debug.Print Rst.Fields(0)
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlToolsSQLServer.TestSPRecordsourceMitParameter"
    Resume PROC_EXIT

End Sub

'Gespeicherte Prozedur: siehe oben

Public Function SPRecordsourceMitParameter(strStoredProcedure As String, strVerbindungszeichenfolge As String, ParamArray varParameter() As Variant) As String
    ' Comments:
    ' Params  : strStoredProcedure
    '           strVerbindungszeichenfolge
    '           varParameter()
    ' Returns : String
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim strParameter As String
    Dim strPassThrough As String
    Set dbsDb = CurrentDb
    strPassThrough = "pt" & strStoredProcedure
    strPassThrough = Replace(strPassThrough, ".", "_")
    On Error Resume Next
    dbsDb.QueryDefs.Delete strPassThrough
    On Error GoTo 0
    Set qdf = dbsDb.CreateQueryDef(strPassThrough)
    strParameter = Parameterliste(varParameter)
    With qdf
        .Connect = strVerbindungszeichenfolge
        .sql = "EXEC " & strStoredProcedure & " " & strParameter
    End With
    Set dbsDb = Nothing
    SPRecordsourceMitParameter = strPassThrough
End Function

'Für Formular frmTabellenVerknuepfen

Public Sub TabelleVerknuepfen(strTabelleAccess As String, strTabelleSQLServer As String, strVerbindungszeichenfolge As String)
    ' Comments:
    ' Params  : strTabelleAccess
    '           strTabelleSQLServer
    '           strVerbindungszeichenfolge
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim tdf As TableDef
    Set dbsDb = CurrentDb
    On Error Resume Next
    dbsDb.TableDefs.Delete strTabelleAccess
    On Error GoTo 0
    Set tdf = dbsDb.CreateTableDef(strTabelleAccess)
    tdf.Connect = strVerbindungszeichenfolge
    tdf.SourceTableName = strTabelleSQLServer
    dbsDb.TableDefs.Append tdf
    dbsDb.TableDefs(strTabelleAccess).RefreshLink
    Application.RefreshDatabaseWindow

    Debug.Print "zuletzt verknüpft: " & strTabelleSQLServer

    DoEvents

End Sub

