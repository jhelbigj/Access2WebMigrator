Attribute VB_Name = "basMaStRAufrufe"
' Module     : basMaStRAufrufe
' Description:
' Procedures : Datenabruf(opt As OptionenDatenabruf)
'              Datenaktualisierung()
'              AufrufDirektAktive()
'              AufrufDirektAktive_Test()
'              StatusInternUpdate(strEinheitMaStRNummer As String, intIDStatusIntern As Integer)
'              StagingtabellenLeeren()
'              Datenabgleich()
'              TrefferNBP(nbp As gtypNBPIdentifikation) As String
'              SucheEDB(edb As gtypEDBSuche) As String
'              NBPSucheStraﬂe(strAnfang As String) As ADODB.Recordset
'              NBPsAblehnen()
'              IdentifikationHerstellen(Optional bytMastrNummernEdbNachtragen As Byte = 0)
'              SetKorrekturVorschlagEnheit(strEinheitMaStRNummer As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mstrSQL As String
Private mstrParameter As String
Public kve As KorrekturVorschlagEinheit
Public kva As KorrekturvorschlagAnlagenbetreiber
Public ker As KlaerungErforderlich
Public fva As FristVerl‰ngerungAnlegen
Private mRst As ADODB.Recordset

Public Sub Datenabruf(opt As OptionenDatenabruf)
    ' Comments:
    ' Params  : opt
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngReferenceIDSSISAufruf As Long
    Dim blnLokal As Boolean

    Select Case opt
        Case OptionenDatenabruf.Nachtlauf
            Datenaktualisierung
        Case OptionenDatenabruf.AufrufeDirekt
            AufrufDirektAktive
    End Select

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.Datenabruf"
    Resume PROC_EXIT

End Sub

Public Sub Datenaktualisierung()
    ' Comments:
    ' Params  :
    ' Modified:

    'localhost (HP1): EXEC msdb.dbo.sp_start_job @job_id=N'f17fe354-3be3-466c-954e-ec5ad24d9c2e'
    '
    'Test:
    'EXEC msdb.dbo.sp_start_job @job_id=N'ef1d1d3a-5964-4b21-8b32-1289cbb110ab'
    '
    'Prod:
    'EXEC msdb.dbo.sp_start_job @job_id=N'8d391342-b135-40ab-a374-451c84a75e1d'

    On Error GoTo PROC_ERR

    Dim strConnectionString As String

    strConnectionString = objConn.ConnectionString

    If InStr(strConnectionString, "DESKTOP-5KTVNEJ") <> 0 Then
        mstrSQL = "EXEC msdb.dbo.sp_start_job @job_id=N'f17fe354-3be3-466c-954e-ec5ad24d9c2e'"
    ElseIf InStr(strConnectionString, "10.153.82.35, 6201") <> 0 Then
        mstrSQL = "EXEC msdb.dbo.sp_start_job @job_id=N'ef1d1d3a-5964-4b21-8b32-1289cbb110ab'"
    ElseIf InStr(strConnectionString, "10.153.82.34, 6201") <> 0 Then
        mstrSQL = "EXEC msdb.dbo.sp_start_job @job_id=N'8d391342-b135-40ab-a374-451c84a75e1d'"
    Else
        MsgBox "Falsche SQL-Anweisung", vbCritical, "Job kann nicht gestartet werden"
        Exit Sub
    End If

    objConn.Execute mstrSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.Datenaktualisierung"
    Resume PROC_EXIT

End Sub

Public Sub AufrufDirektAktive()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strPfadMaStRCoreImportLib_Manuell As String
    Dim strVorgang As String 'noch setzen!

    mstrSQL = "EXEC mastr.gpAufrufeDirekt_Aktive @Vorgang = '" & strVorgang & "'"
    Set mRst = RstC(mstrSQL)

    strPfadMaStRCoreImportLib_Manuell = CStr(OptionLesen("PfadMaStRCoreImportLib_Manuell", cu.IDBenutzer))

    Do While Not mRst.EOF
        mstrParameter = Nz(mRst!Parameter)
        mstrParameter = Replace(mstrParameter, "C:\MaStR", strPfadMaStRCoreImportLib_Manuell)
        '        Debug.Print mstrParameter
        RunApplication mstrParameter
        mRst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.AufrufDirektAktive"
    Resume PROC_EXIT

End Sub

Public Sub AufrufDirektAktive_Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    SetVar "Vorgang", "034992EE-3F8A-4153-8AF5-0271A2C4C222"
    AufrufDirektAktive

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.AufrufDirektAktive_Test"
    Resume PROC_EXIT

End Sub

Public Sub StatusInternUpdate(strEinheitMaStRNummer As String, intIDStatusIntern As Integer)
    ' Comments:
    ' Params  : strEinheitMaStRNummer
    '           intIDStatusIntern
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute "EXEC mastrn.gpStatusIntern_Update '" & strEinheitMaStRNummer & "', " & intIDStatusIntern

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.StatusInternUpdate"
    Resume PROC_EXIT

End Sub

Public Sub StagingtabellenLeeren()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute ("EXEC mastr.gpTruncate_Komplett")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.StagingtabellenLeeren"
    Resume PROC_EXIT

End Sub

Public Sub Datenabgleich()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute ("EXEC mastr.gpDatenabgleich")
    MsgBox "Datenabgleich beendet", vbInformation

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.Datenabgleich"
    Resume PROC_EXIT

End Sub

Public Function TrefferNBP(nbp As gtypNBPIdentifikation) As String
    ' Comments:
    ' Params  : nbp
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    mstrSQL = ""

    If nbp.netzbetreiberpruefungId <> 0 Then
        mstrSQL = mstrSQL & " @netzbetreiberpruefungId = " & nbp.netzbetreiberpruefungId
    End If

    If nbp.EinheitMastrNummer <> "" Then
        mstrSQL = mstrSQL & " @EinheitMastrNummer = '" & nbp.EinheitMastrNummer & "'"
    End If

    If nbp.TrefferAdresse <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @TrefferAdresse = " & nbp.TrefferAdresse
        Else
            mstrSQL = " @TrefferAdresse = " & nbp.TrefferAdresse
        End If
    End If

    If nbp.TrefferAnlagenschluessel <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @TrefferAnlagenschluessel = " & nbp.TrefferAnlagenschluessel
        Else
            mstrSQL = " @TrefferAnlagenschluessel = " & nbp.TrefferAnlagenschluessel
        End If
    End If

    If nbp.TrefferIdentNr <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @TrefferIdentNr = " & nbp.TrefferIdentNr
        Else
            mstrSQL = "@TrefferIdentNr = " & nbp.TrefferIdentNr
        End If
    End If

    If nbp.TrefferIBDatumLeistung <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @TrefferIBDatumLeistung = " & nbp.TrefferIBDatumLeistung
        Else
            mstrSQL = "@TrefferIBDatumLeistung = " & nbp.TrefferIBDatumLeistung
        End If
    End If

    If nbp.FilterNBPStatus <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @FilterNBPStatus = '" & nbp.FilterNBPStatus & "'"
        Else
            mstrSQL = "@FilterNBPStatus = '" & nbp.FilterNBPStatus & "'"
        End If
    End If

    If nbp.FilterStatusEinheittyp <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @FilterStatusEinheittyp = '" & nbp.FilterStatusEinheittyp & "'"
        Else
            mstrSQL = "@FilterStatusEinheittyp = '" & nbp.FilterStatusEinheittyp & "'"
        End If
    End If

    If nbp.FilterStatusInternLokation <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @IDStatusInternLokation = " & nbp.FilterStatusInternLokation
        Else
            mstrSQL = "@IDStatusInternLokation = '" & nbp.FilterStatusInternLokation & "'"
        End If
    End If

    If nbp.FilterStatusInternNBP <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @IDStatusInternNBP = " & nbp.FilterStatusInternNBP
        Else
            mstrSQL = "@IDStatusInternNBP = '" & nbp.FilterStatusInternNBP & "'"
        End If
    End If

    If nbp.InbetriebnahmedatumMin <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @InbetriebnahmedatumMin = " & DatumBearbeiten(nbp.InbetriebnahmedatumMin, blnMitKomma:=False)
        Else
            mstrSQL = "@InbetriebnahmedatumMin = " & DatumBearbeiten(nbp.InbetriebnahmedatumMin, blnMitKomma:=False)
        End If
    ElseIf nbp.InbetriebnahmedatumMax <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @InbetriebnahmedatumMax = " & DatumBearbeiten(nbp.InbetriebnahmedatumMax, blnMitKomma:=False)
        Else
            mstrSQL = "@InbetriebnahmedatumMax = " & DatumBearbeiten(nbp.InbetriebnahmedatumMax, blnMitKomma:=False)
        End If
    End If
    
    If nbp.RegistrierungsDatumMin <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @RegistrierungsDatumMin = " & DatumBearbeiten(nbp.RegistrierungsDatumMin, blnMitKomma:=False)
        Else
            mstrSQL = "@RegistrierungsDatumMin = " & DatumBearbeiten(nbp.RegistrierungsDatumMin, blnMitKomma:=False)
        End If
    ElseIf nbp.RegistrierungsDatumMax <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @RegistrierungsDatumMax = " & DatumBearbeiten(nbp.RegistrierungsDatumMax, blnMitKomma:=False)
        Else
            mstrSQL = "@RegistrierungsDatumMax = " & DatumBearbeiten(nbp.RegistrierungsDatumMax, blnMitKomma:=False)
        End If
    End If

    If nbp.PruefungsstartTerminMin <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @pruefungsstartTerminMin = " & DatumBearbeiten(nbp.PruefungsstartTerminMin, blnMitKomma:=False)
        Else
            mstrSQL = "@pruefungsstartTerminMin = " & DatumBearbeiten(nbp.PruefungsstartTerminMin, blnMitKomma:=False)
        End If
    ElseIf nbp.PruefungsstartTerminMax <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @pruefungsstartTerminMax = " & DatumBearbeiten(nbp.PruefungsstartTerminMax, blnMitKomma:=False)
        Else
            mstrSQL = "@pruefungsstartTerminMax = " & DatumBearbeiten(nbp.PruefungsstartTerminMax, blnMitKomma:=False)
        End If
    End If

    If nbp.BruttoleistungMin <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @BruttoleistungMin = " & nbp.BruttoleistungMin
        Else
            mstrSQL = "@BruttoleistungMin = " & nbp.BruttoleistungMin
        End If
    ElseIf nbp.BruttoleistungMax <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @BruttoleistungMax = " & nbp.BruttoleistungMax
        Else
            mstrSQL = "@BruttoleistungMax = " & nbp.BruttoleistungMax
        End If
    End If

    If nbp.Ort <> "" Then
        mstrSQL = mstrSQL & ", @Ort = '" & nbp.Ort & "'"
    End If

    'Task-263
    If nbp.Kategorie <> "" Then
        mstrSQL = mstrSQL & ", @Kategorie = '" & nbp.Kategorie & "'"
    End If

    mstrSQL = mstrSQL & ", @AlleSpeicher = " & nbp.AlleSpeicher

    If nbp.Sortierung <> 0 Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @ArtSortierung = '" & nbp.Sortierung & "'"
        Else
            mstrSQL = "@ArtSortierung = '" & nbp.Sortierung & "'"
        End If
    End If
    

    If nbp.FristDatumMin <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @AktuelleFristMin = " & DatumBearbeiten(nbp.FristDatumMin, blnMitKomma:=False)
        Else
            mstrSQL = "@AktuelleFristMin = " & DatumBearbeiten(nbp.FristDatumMin, blnMitKomma:=False)
        End If
    ElseIf nbp.FristDatumMax <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @AktuelleFristMax = " & DatumBearbeiten(nbp.FristDatumMax, blnMitKomma:=False)
        Else
            mstrSQL = "@AktuelleFristMax = " & DatumBearbeiten(nbp.FristDatumMax, blnMitKomma:=False)
        End If
    End If

    mstrSQL = "EXEC mastrn.gpMaStRBasisSuche " & mstrSQL

    TrefferNBP = mstrSQL

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.TrefferNBP"
    Resume PROC_EXIT

End Function

Public Function SucheEDB(edb As gtypEDBSuche) As String
    ' Comments:
    ' Params  : edb
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    mstrSQL = ""

    If edb.IDTA <> 0 Then
        'Sonderfall, kann sofort gefunden werden
        mstrSQL = " @IDTA = " & edb.IDTA
        mstrSQL = "EXEC mastrn.gpBasisEDB_Suche " & mstrSQL
        SucheEDB = mstrSQL
        Exit Function
    End If

    If edb.IdentNr <> 0 Then
        'Sonderfall, kann sofort gefunden werden
        mstrSQL = " @IdentNr = " & edb.IdentNr
        mstrSQL = "EXEC mastrn.gpBasisEDB_Suche " & mstrSQL
        SucheEDB = mstrSQL
        Exit Function
    End If

    If edb.AOPLZ <> "" Then
        mstrSQL = " @AOPLZ = '" & edb.AOPLZ & "'"
    End If

    If edb.AOStraﬂe <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @AOStraﬂe = '" & edb.AOStraﬂe & "'"
        Else
            mstrSQL = " @AOStraﬂe = '" & edb.AOStraﬂe & "'"
        End If
    End If

    If edb.Anlagenschluessel <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @Anlagenschluessel = '" & edb.Anlagenschluessel & "'"
        Else
            mstrSQL = " @Anlagenschluessel = '" & edb.Anlagenschluessel & "'"
        End If
    End If

    If edb.Vorname <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @Vorname = '" & edb.Vorname & "'"
        Else
            mstrSQL = " @Vorname = '" & edb.Vorname & "'"
        End If
    End If

    If edb.Nachname <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @Nachname = '" & edb.Nachname & "'"
        Else
            mstrSQL = " @Nachname = '" & edb.Nachname & "'"
        End If
    End If

    If edb.Adresse <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @Adresse = '" & edb.Adresse & "'"
        Else
            mstrSQL = " @Adresse = '" & edb.Adresse & "'"
        End If
    End If

    If edb.EinheitMastrNummer <> "" Then
        If Len(mstrSQL) <> 0 Then
            mstrSQL = mstrSQL & ", @EinheitMastrNummer = '" & edb.EinheitMastrNummer & "'"
        Else
            mstrSQL = " @EinheitMastrNummer = '" & edb.EinheitMastrNummer & "'"
        End If
    End If

    mstrSQL = "EXEC mastrn.gpBasisEDB_Suche " & mstrSQL

    SucheEDB = mstrSQL

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.SucheEDB"
    Resume PROC_EXIT

End Function

Public Function NBPSucheStraﬂe(strAnfang As String) As ADODB.Recordset
    ' Comments:
    ' Params  : strAnfang
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Set NBPSucheStraﬂe = objConn.Execute("EXEC mastrN.gpNBPSucheStraﬂe '" & strAnfang & "'")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.NBPSucheStraﬂe"
    Resume PROC_EXIT

End Function

Public Sub NBPsAblehnen()
    ' Comments:
    ' Params  :
    ' Modified:

    Dim Rst As ADODB.Recordset

    On Error GoTo PROC_ERR

    objConn.Execute "EXEC mastrN.gpNBPListeAblehnen"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.NBPsAblehnen"
    Resume PROC_EXIT

End Sub

Public Sub IdentifikationHerstellen()
    ' Comments:
    ' Params  : bytMastrNummernEdbNachtragen
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngReturnValue As Long
    Dim lngIDTA As Long
    Dim strEinheitMaStRNummer As String
    Dim cmd As ADODB.Command
    Dim Rst As ADODB.Recordset

    lngIDTA = GetVar("IDTA")
    strEinheitMaStRNummer = GetVar("EinheitMaStRNummer")

    Set cmd = fCmd("dbo.gpIdentifikationHerstellen_Gueltigkeitspruefungen")
    With cmd.Parameters
        .Item("@IDTA") = lngIDTA
        .Item("@EinheitMaStRNummer") = strEinheitMaStRNummer
    End With

    '    mstrSQL = "EXEC dbo.IdentifikationHerstellen_Gueltigkeitspruefungen @IDTA = " & lngIDTA & ", @EinheitMaStRNummer = '" & strEinheitMaStRNummer & "'"
    '    Debug.Print mstrSQL

    cmd.Execute
    lngReturnValue = cmd.Parameters("@Return_Value")

    If lngReturnValue < 0 Then
        Select Case lngReturnValue
            Case -1
                MsgBox "Es gibt bereits eine Zuordnung dieser Einheit '" & strEinheitMaStRNummer & "' zur selben Techn. Anlage " & lngIDTA & ".", vbInformation, "Zuordnung nicht mˆglich:"
            Case -2
                MsgBox "Diese Einheit ist bereits einer (anderen) Techn. Anlage zugeordnet", vbInformation, "Zuordnung nicht mˆglich:"
            Case -3
                MsgBox "Diese Techn. Anlage ist bereits einer anderen Einheit zugeordnet", vbInformation, "Zuordnung nicht mˆglich:"
            Case -4
                MsgBox "Einheit hat schon NAPs zugewiesen bekommen.", vbInformation, "Zuordnung nicht mˆglich:"
            Case -5
                MsgBox "In der Anlage steht keine Netzzugangsebene.", vbInformation, "Zuordnung nicht mˆglich:"
            Case -6
                MsgBox "Siehe Fehler in Tabelle dbo.Fehlerinfos.", vbInformation, "Diesen Fehler bitte melden an Hr. Sˆtemann."
        End Select

        SetVar "IDStatusInternLokation", 0
        Exit Sub

    End If

    '    mstrSQL = "EXEC dbo.gpIdentifikationHerstellen @IDTA = " & lngIDTA & ", @EinheitMaStRNummer = '" & strEinheitMaStRNummer & "'"
    '    Debug.Print mstrSQL

    Set cmd = fCmd("dbo.gpIdentifikationHerstellen")
    With cmd.Parameters
        .Item("@IDTA") = lngIDTA
        .Item("@EinheitMaStRNummer") = strEinheitMaStRNummer
    End With

    Set Rst = cmd.Execute

    If Not Rst Is Nothing Then
        SetVar "IDStatusInternLokation", Nz(Rst!IDStatusInternLokation)
    Else
        SetVar "IDStatusInternLokation", 0
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.IdentifikationHerstellen"
    Resume PROC_EXIT

End Sub

Public Function KVEinheitSQL() As String

    On Error GoTo PROC_ERR

    mstrSQL = "EXEC xmastr.gpSetKorrekturVorschlagEinheit_Aufruf "
    mstrSQL = mstrSQL & " @EinheitMastrNummer = N'" & kve.EinheitMastrNummer & "', "
    mstrSQL = mstrSQL & "@netzbetreiberpruefungId = " & kve.netzbetreiberpruefungId & ", "
    mstrSQL = mstrSQL & "@netzbetreiberpruefungTicketId = " & kve.netzbetreiberpruefungTicketId & ", "
    mstrSQL = mstrSQL & "@BemerkungEinheit = N'" & kve.BemerkungEinheit & "', "
    mstrSQL = mstrSQL & "@Inbetriebnahmedatum = " & DatumBearbeiten(kve.Inbetriebnahmedatum)
    mstrSQL = mstrSQL & "@DatumEndgueltigeStilllegung = " & DatumBearbeiten(kve.DatumEndgueltigeStilllegung)
    mstrSQL = mstrSQL & "@Land = N'" & kve.Land & "', "
    mstrSQL = mstrSQL & "@Bundesland = N'" & kve.Bundesland & "', "
    mstrSQL = mstrSQL & "@Postleitzahl = N'" & kve.Postleitzahl & "', "
    mstrSQL = mstrSQL & "@Ort = N'" & HochkommaErsetzen(kve.Ort) & "', "
    mstrSQL = mstrSQL & "@Strasse = N'" & HochkommaErsetzen(kve.Strasse) & "', "
    mstrSQL = mstrSQL & "@Hausnummer = N'" & kve.Hausnummer & "', "
    mstrSQL = mstrSQL & "@FlurFlurstuecknummern = N'" & kve.FlurFlurstuecknummern & "', "
    mstrSQL = mstrSQL & "@Bruttoleistung = " & ZahlBearbeiten(kve.Bruttoleistung) & ", "
    mstrSQL = mstrSQL & "@zugeordneteWirkleistungWechselrichter = " & ZahlBearbeiten(kve.zugeordneteWirkleistungWechselrichter) & ", "
    mstrSQL = mstrSQL & "@FernsteuerbarkeitNb = " & kve.FernsteuerbarkeitNb & ", "
    mstrSQL = mstrSQL & "@EegInbetriebnahmedatum = " & DatumBearbeiten(kve.EegInbetriebnahmedatum)
    mstrSQL = mstrSQL & "@InstallierteLeistung = " & ZahlBearbeiten(kve.InstallierteLeistung) & ", "
    mstrSQL = mstrSQL & "@AnlagenschluesselEeg = '" & kve.AnlagenschluesselEeg & "', "
    mstrSQL = mstrSQL & "@Leistungsbegrenzung = '" & kve.Leistungsbegrenzung & "', "
    mstrSQL = mstrSQL & "@AnzahlModule = " & kve.AnzahlModule & ", "
    mstrSQL = mstrSQL & "@Lage = N'" & kve.Lage & "', "
    mstrSQL = mstrSQL & "@HerstellerId = " & kve.HerstellerId & ", "
    mstrSQL = mstrSQL & "@NutzbareSpeicherkapazitaet = " & ZahlBearbeiten(kve.NutzbareSpeicherkapazitaet) & ", "
    mstrSQL = mstrSQL & "@Energietraeger = N'" & kve.Energietraeger & "', "
    mstrSQL = mstrSQL & "@Biomasseart = N'" & kve.Biomasseart & "', "
    mstrSQL = mstrSQL & "@DatumDesBetreiberwechsels = " & DatumBearbeiten(kve.DatumDesBetreiberwechsels)

    mstrSQL = mstrSQL & "@AdresseAOEinzelfelderGleich = " & kve.AdresseAOEinzelfelderGleich & ", "
    mstrSQL = mstrSQL & "@AdresseGPEinzelfelderGleich = " & kve.AdresseGPEinzelfelderGleich & ", "
    mstrSQL = mstrSQL & "@AnlagenschluesselEegGleich = " & kve.AnlagenschluesselEegGleich & ", "
    mstrSQL = mstrSQL & "@AnzahlModuleGleich = " & kve.AnzahlModuleGleich & ", "
    mstrSQL = mstrSQL & "@AuﬂerbetriebnahmedatumGleich = " & kve.AuﬂerbetriebnahmedatumGleich & ", "
    mstrSQL = mstrSQL & "@BruttoleistungGleich = " & kve.BruttoleistungGleich & ", "
    mstrSQL = mstrSQL & "@EegInbetriebnahmedatumGleich = " & kve.EegInbetriebnahmedatumGleich & ", "
    mstrSQL = mstrSQL & "@FernsteuerbarkeitNbGleich = " & kve.FernsteuerbarkeitNbGleich & ", "
    mstrSQL = mstrSQL & "@Hoechstbemessungsleistung = " & kve.Hoechstbemessungsleistung & ", "
    mstrSQL = mstrSQL & "@InbetriebnahmedatumGleich = " & kve.InbetriebnahmedatumGleich & ", "
    mstrSQL = mstrSQL & "@InselbetriebsfaehigkeitKorrektur = " & kve.InselbetriebsfaehigkeitKorrektur & ", "
    mstrSQL = mstrSQL & "@InstallierteLeistungGleich = " & kve.InstallierteLeistungGleich & ", "
    mstrSQL = mstrSQL & "@LagePVGleich = " & kve.LagePVGleich & ", "
    mstrSQL = mstrSQL & "@LeistungsbegrenzungGleich = " & kve.LeistungsbegrenzungGleich & ", "
    mstrSQL = mstrSQL & "@MieterstromZugeordnetKV = " & kve.MieterstromZugeordnetKV & ", "
    mstrSQL = mstrSQL & "@SchwarzstartfaehigkeitKorrektur = " & kve.SchwarzstartfaehigkeitKorrektur & ", "
    mstrSQL = mstrSQL & "@ZugeordneteWirkleistungWechselrichterGleich = " & kve.ZugeordneteWirkleistungWechselrichterGleich & ", "
    mstrSQL = mstrSQL & "@DatumDesBetreiberwechselsGleich = " & kve.DatumDesBetreiberwechselsGleich & ", "
    mstrSQL = mstrSQL & "@HerstellerWindGleich =  " & kve.HerstellerWindGleich & ", "
    
    'Task-241, 27.03.2024
    mstrSQL = mstrSQL & "@EinspeiseartGleich = " & kve.EinspeiseartGleich & ", "
    mstrSQL = mstrSQL & "@Einspeisungsart = N'" & kve.EinspeisungsartKV & "'"

    KVEinheitSQL = mstrSQL

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.KVEinheitSQL"
    Resume PROC_EXIT

End Function

Public Function KVAnlagenbetreiberSQL() As String
'ALTER PROCEDURE mastrn.gpSetKorrekturvorschlagEinheitAnlagenbetreiber
'    @netzbetreiberpruefungId       INT,
'    @netzbetreiberpruefungTicketId INT,
'    @PersonenartGleich             BIT            = NULL,
'    @RechtsformGleich              BIT            = NULL,
'    @MarktakteurVornameGleich      BIT            = NULL,
'    @MarktakteurNachnameGleich     BIT            = NULL,
'    @MarktakteurFirmennameGleich   BIT            = NULL,
'    @GPAdresseGleich               BIT            = NULL,
'    @Personenart                   INT            = NULL,
'    @RechtsformId                  INT            = NULL,
'    @Vorname                       NVARCHAR(250)  = NULL,
'    @Nachname                      NVARCHAR(250)  = NULL,
'    @Firmenname                    NVARCHAR(250)  = NULL,
'    @Postleitzahl                  NVARCHAR(250)  = NULL,
'    @Ort                           NVARCHAR(250)  = NULL,
'    @Strasse                       NVARCHAR(250)  = NULL,
'    @Hausnummer                    NVARCHAR(250)  = NULL,
'AS
    
    mstrSQL = "EXEC mastrn.gpSetKorrekturvorschlagEinheitAnlagenbetreiber "
    mstrSQL = mstrSQL & "@netzbetreiberpruefungId = " & kva.netzbetreiberpruefungId & ", "
    mstrSQL = mstrSQL & "@netzbetreiberpruefungTicketId = " & kva.netzbetreiberpruefungTicketId & ", "
    mstrSQL = mstrSQL & "@PersonenartGleich = " & kva.PersonenartGleich & ", "
    mstrSQL = mstrSQL & "@RechtsformGleich = " & kva.RechtsformGleich & ", "
    mstrSQL = mstrSQL & "@MarktakteurVornameGleich = " & kva.MarktakteurVornameGleich & ", "
    mstrSQL = mstrSQL & "@MarktakteurNachnameGleich = " & kva.MarktakteurNachnameGleich & ", "
    mstrSQL = mstrSQL & "@MarktakteurFirmennameGleich = " & kva.MarktakteurFirmennameGleich & ", "
    mstrSQL = mstrSQL & "@GPAdresseGleich = " & kva.GPAdresseGleich & ", "
    mstrSQL = mstrSQL & "@Personenart = '" & kva.Personenart & "', "
    mstrSQL = mstrSQL & "@RechtsformId = " & kva.RechtsformId & ", "
    mstrSQL = mstrSQL & "@Vorname = '" & kva.MarktakteurVorname & "', "
    mstrSQL = mstrSQL & "@Nachname = '" & kva.MarktakteurNachname & "', "
    mstrSQL = mstrSQL & "@Firmenname = '" & kva.Firmenname & "', "
    mstrSQL = mstrSQL & "@Postleitzahl = '" & kva.PLZ & "', "
    mstrSQL = mstrSQL & "@Ort = '" & kva.OrtGP & "', "
    mstrSQL = mstrSQL & "@Strasse = '" & kva.StrasseGP & "', "
    mstrSQL = mstrSQL & "@Hausnummer = '" & kva.HausNrGP & "', "
    mstrSQL = mstrSQL & "@BemerkungAnlagenbetreiber = '" & kva.BemerkungAnlagenbetreiber & "', "
    mstrSQL = mstrSQL & "@Anrede = '" & kva.Anrede & "', "
    mstrSQL = mstrSQL & "@AnredeZuPruefen = " & kva.AnredeZuPruefen

    KVAnlagenbetreiberSQL = mstrSQL
    
End Function

Public Function KlaerungErforderlichSQL() As String
    
    mstrSQL = "EXEC mastrn.gpSetKlaerungErforderlich "
    mstrSQL = mstrSQL & "@NetzbetreiberpruefungTicketId = " & ker.netzbetreiberpruefungTicketId & ", "
    mstrSQL = mstrSQL & "@NetzbetreiberpruefungId = " & ker.netzbetreiberpruefungId & ", "
    mstrSQL = mstrSQL & "@KlaerungsGrund = '" & ker.klaerungsGrund & "', "
    mstrSQL = mstrSQL & "@Beschreibung = '" & ker.Beschreibung & "', "
    mstrSQL = mstrSQL & "@MastrNummerAndereEinheit = '" & ker.MastrNummerAndereEinheit & "' "
    mstrSQL = mstrSQL & "@MastrNummerAndererAnlagenbetreiber = '" & ker.MastrNummerAndererAnlagenbetreiber & "' "
    
    KlaerungErforderlichSQL = mstrSQL
    
End Function

Public Function FristVerlaengerungsAntragSQL() As String
    
    mstrSQL = "EXEC mastrn.gpSetAntragAufFristverlaengerung "
    mstrSQL = mstrSQL & "@NetzbetreiberpruefungTicketId = " & fva.netzbetreiberpruefungTicketId & ", "
    mstrSQL = mstrSQL & "@NetzbetreiberpruefungId = " & fva.netzbetreiberpruefungId & ", "
    mstrSQL = mstrSQL & "@FristverlaengerungsGrund = '" & fva.FristverlaengerungsGrund & "', "
    mstrSQL = mstrSQL & "@Beschreibung = '" & fva.Beschreibung & "'"
    
    FristVerlaengerungsAntragSQL = mstrSQL
    
End Function

Public Function HochkommaErsetzen(strInput As String)

    On Error GoTo PROC_ERR

    HochkommaErsetzen = Replace(strInput, "'", "''")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.HochkommaErsetzen"
    Resume PROC_EXIT

End Function

Public Function ZahlBearbeiten(strInput As String) As String

    On Error GoTo PROC_ERR

    If strInput = "0" Or strInput = "" Then
        strInput = "NULL"
    End If

    ZahlBearbeiten = Replace(strInput, ",", ".")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.ZahlBearbeiten"
    Resume PROC_EXIT

End Function

Public Function DatumBearbeiten(strInput As String, Optional blnMitKomma As Boolean = True) As String

    On Error GoTo PROC_ERR

    Dim strOutput As String

    If strInput = "0" Or strInput = "" Then
        strOutput = "NULL, "
    Else
        strOutput = "N'" & ISODATUM(strInput) & IIf(blnMitKomma = True, "', ", "'")
    End If

    DatumBearbeiten = strOutput

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.DatumBearbeiten"
    Resume PROC_EXIT

End Function

Public Function GetStatusInternNBPAktiv(lngNetzbetreiberpruefungId As Long) As StatusInternNBP

    On Error GoTo PROC_ERR

    Dim sin As StatusInternNBP

    mstrSQL = "EXEC mastrG.gpStatusInternNBPAktiv_GetOne @netzbetreiberpruefungId = " & lngNetzbetreiberpruefungId
    Set mRst = objConn.Execute(mstrSQL)
    If Not mRst.EOF Then
        With mRst
            sin.netzbetreiberpruefungId = !netzbetreiberpruefungId
            sin.IDStatusInternNBP = Nz(!IDStatusInternNBP)
            sin.StatusInternNBP = Nz(!StatusInternNBP)
            sin.von = Nz(!von)
            sin.bis = Nz(!bis)
            sin.Aktiv = Nz(!Aktiv)
        End With
    End If

    mRst.Close
    Set mRst = Nothing

    GetStatusInternNBPAktiv = sin

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.GetStatusInternNBPAktiv"
    Resume PROC_EXIT

End Function

Public Function GetBenutzerNBP(lngIDNetzbetreiberpruefung As Long) As Long
    Dim strSQL As String

    On Error GoTo PROC_ERR

    strSQL = "EXEC dbo.gpBenutzerZuNBP_GetOne @IDNetzbetreiberpruefung = " & lngIDNetzbetreiberpruefung

    Set mRst = RstC(strSQL)
    If Not mRst.EOF Then
        GetBenutzerNBP = Nz(mRst!IDBenutzer)
    End If
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basMaStRAufrufe.GetBenutzerNBP"
    Resume PROC_EXIT

End Function

Public Function NBP_IdentAlleDatenKopfOeffnen(lngIDNetzbetreiberpruefung As Long, lngNetzbetreiberpruefungId As Long) As Boolean

    Dim strSQL As String, lngIDBenutzer As Long, blnErgebnis As Boolean
           
    lngIDBenutzer = GetBenutzerNBP(lngIDNetzbetreiberpruefung)
    
    Select Case lngIDBenutzer
        Case 0 'IDBenutzer setzen, danach ˆffnen erlaubt
            strSQL = "EXEC dbo.gpBenutzerZuNBP_Merge @IDBenutzer = " & cu.IDBenutzerIndividuell & ", @IDNetzbetreiberpruefung = " & lngIDNetzbetreiberpruefung
            objConn.Execute strSQL
            blnErgebnis = True
        Case Else 'ˆffnen nicht erlaubt (dass derselbe Benutzer nochmal hier kommt ist unwahrscheinlich!)
            MsgBox "Dieser Datensatz ist bereits in Bearbeitung", vbInformation, "÷ffnen nicht mˆglich:"
    End Select
    
    NBP_IdentAlleDatenKopfOeffnen = blnErgebnis
    
End Function

