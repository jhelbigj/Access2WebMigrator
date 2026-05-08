Attribute VB_Name = "basToolsFrm2"
' Module     : basToolsFrm2
' Description:
' Procedures : Schnellsuche(infos As gtypInfosSchnellsuche, blnSucheErfolgreich As Boolean)
'              IDAnlIDTAEintragenSAP_Ident_AO(lngIDAnl As Long, lngIDTA As Long, lngIDGP As Long)
'              Vorbereitungen() As Boolean
'              FindIDVS_IDGP(lngIDGP As Long) As Long
'              FindIDAnl_VerknuepfungMSStation(strVerknuepfungMSStation As String) As Long
'              FindIDAO_AbLoID(strAbLoID As String) As Long
'              FindIDAO_AnlNr(strAnlNr As String) As Long
'              FindIDAO_EEGAnlagenschluessel(strEEGAnlagenschluessel As String) As Long
'              FindIDAO_IDAnl(lngIDAnl As Long) As Long
'              FindIDAO_MaLoID(strMaLoID As String) As Long
'              FindIDAnl_QMNUM(strQMNUM As String) As Long
'              FindIDAnl_EinheitMaStRNummer(strEinheitMaStRNummer As String) As Long
'              FindIDAnl_EegMastrNummer(strEegMastrNummer As String) As Long
'              FindIDAO_LokationMaStRNummer(strLokationMaStRNummer As String) As Long
'              FindIDAO_MeLo(strMeLo As String) As Long
'              AnlagenzusammenfassungenOeffnen(lngIDAZ As Long)
'              ErmittleEnergieart(lngIDTA As Long) As String
'              FilterStichtag(strStichtag As String) As Boolean
'              GeschaeftspartnerSuche(pGP As gtypParamsGPSuche) As ADODB.Recordset
'              UnterformularAOUebersichtAktualisieren()
'              RegexIsMatch(strInput As String, strPattern As String) As Boolean
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mstrFormular As String
Private mI As gtypInfosSchnellsuche
Private mRst As ADODB.Recordset

Public Function BlnWandeln(blnOriginal As Boolean) As Integer

    On Error GoTo PROC_ERR

    BlnWandeln = blnOriginal * -1

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.BlnWandeln"
    Resume PROC_EXIT

End Function

Public Sub Schnellsuche(infos As gtypInfosSchnellsuche, blnSucheErfolgreich As Boolean)
    ' Comments:
    ' Params  : infos
    '           blnSucheErfolgreich
    ' Modified:

    On Error GoTo Err_cmdSuche_Click

    mI = infos

    If Vorbereitungen = False Then
        Exit Sub
    End If

    Select Case mI.ModusSuche
        Case geSuchmodus.AOStrasse 'ok
            If mI.IDAO = 0 Then
                blnSucheErfolgreich = False
                Exit Sub
            End If
            TempVars.Add "IDAO", mI.IDAO
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.Standort 'ok

            If mI.IDAO = 0 Then
                blnSucheErfolgreich = False
                Exit Sub
            End If

            TempVars.Add "IDAO", mI.IDAO
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.BetreiberCombo

            'Es wird immer IDBP übergeben aus der Combobox; das Folgende evtl. löschen
            If mI.IDGP = 0 Then
                blnSucheErfolgreich = False
                Exit Sub
            End If

            mI.IDVS_Gefunden = FindIDVS_IDGP(mI.IDGP)

            TempVars.Add "IDGP", mI.IDGP
            TempVars.Add "IDVS", mI.IDVS_Gefunden
            mstrFormular = "Test_Struktur_E1_gp"

        Case geSuchmodus.BetreiberTB, geSuchmodus.EEGAnlagenschluessel, geSuchmodus.VerknuepfungMSStation

            If mI.AnlBetreiber = "" And mI.EEGAnlagenschluessel = "" And mI.VerknuepfungMSStation = "" Then
                blnSucheErfolgreich = False
                Exit Sub
            End If

            If mI.AnlBetreiber <> "" Then
                TempVars.Add "AnlBetreiber", mI.AnlBetreiber
            ElseIf mI.EEGAnlagenschluessel <> "" Then
                TempVars.Add "Anlagenschluessel", mI.EEGAnlagenschluessel
            ElseIf mI.VerknuepfungMSStation <> "" Then
                TempVars.Add "VerknuepfungMSStation", mI.VerknuepfungMSStation
            End If

            mstrFormular = "Liste_Anlagen_Quick"

        Case geSuchmodus.Anlagennummer

            mI.IDAO_Gefunden = FindIDAO_AnlNr(mI.AnlNr)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.IDAnlage

            mI.IDAO_Gefunden = FindIDAO_IDAnl(mI.IDAnl)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.QMNUM

            mI.IDAnl_Gefunden = FindIDAnl_QMNUM(mI.QMNUM)
            TempVars.Add "IDAnl", mI.IDAnl_Gefunden
            mstrFormular = "Liste_Anlagen_Quick"

        Case geSuchmodus.EinheitMastrNummer

            mI.IDAnl_Gefunden = FindIDAnl_EinheitMaStRNummer(mI.EinheitMastrNummer)
            If mI.IDAnl_Gefunden = 0 Then
                Exit Sub
            End If
            TempVars.Add "IDAnl", mI.IDAnl_Gefunden
            mstrFormular = "Liste_Anlagen_Quick"

        Case geSuchmodus.EegMastrNummer

            mI.IDAnl_Gefunden = FindIDAnl_EegMastrNummer(mI.EegMastrNummer)
            If mI.IDAnl_Gefunden = 0 Then
                Exit Sub
            End If
            TempVars.Add "IDAnl", mI.IDAnl_Gefunden
            mstrFormular = "Liste_Anlagen_Quick"

        Case geSuchmodus.LokationMaStRNummer

            mI.IDAO_Gefunden = FindIDAO_LokationMaStRNummer(mI.LokationMaStRNummer)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.MaLoID

            mI.IDAO_Gefunden = FindIDAO_MaLoID(mI.MaLoID)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.AbLoID

            mI.IDAO_Gefunden = FindIDAO_AbLoID(mI.AbLoID)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"

        Case geSuchmodus.MeLo

            mI.IDAO_Gefunden = FindIDAO_MeLo(mI.MeLo)
            TempVars.Add "IDAO", mI.IDAO_Gefunden
            mstrFormular = "Test_struktur_E1_ao"
            
        Case geSuchmodus.TRID
        
            mI.IDAnl_Gefunden = FindIDAnl_TRID(mI.TRID)
            TempVars.Add "IDAnl", mI.IDAnl_Gefunden
            mstrFormular = "Liste_Anlagen_Quick"
        
        Case geSuchmodus.SRID
        
            mI.IDAnl_Gefunden = FindIDAnl_SRID(mI.SRID)
            TempVars.Add "IDAnl", mI.IDAnl_Gefunden
            mstrFormular = "Liste_Anlagen_Quick"

    End Select

    DoCmd.OpenForm mstrFormular

    blnSucheErfolgreich = True

Exit_cmdSuche_Click:
    Exit Sub

Err_cmdSuche_Click:
    MsgBox Err.Description
    Resume Exit_cmdSuche_Click

End Sub

Public Sub IDAnlIDTAEintragenSAP_Ident_AO(lngIDAnl As Long, lngIDTA As Long, lngIDGP As Long)
    ' Comments:
    ' Params  : lngIDAnl
    '           lngIDTA
    '           lngIDGP
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDTA = 0 Then
        MsgBox "Die Anlage wird übernommen", vbInformation, "Info:"
    Else
        MsgBox "Die Anlage und die Techn. Anlage werden übernommen", vbInformation, "Info:"
    End If

    With Form_SAP_Ident_AO
        !IDAnl = lngIDAnl
        !IDTA = IIf(lngIDTA = 0, "", lngIDTA)
        !IDGP = lngIDGP
    End With

    DoEvents

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.IDAnlIDTAEintragenSAP_Ident_AO"
    Resume PROC_EXIT

End Sub

Private Function Vorbereitungen() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim intLaenge As Integer

    Select Case mI.ModusSuche
        Case geSuchmodus.AOStrasse
            If mI.IDAO = 0 Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.Standort
            If mI.IDAO = 0 Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.BetreiberCombo
            If mI.IDGP = 0 Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.BetreiberTB
            If mI.AnlBetreiber = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.Anlagennummer
            If mI.AnlNr = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.IDAnlage
            If mI.IDAnl = 0 Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.QMNUM
            If mI.QMNUM = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.EinheitMastrNummer
            If mI.EinheitMastrNummer = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.EegMastrNummer
            If mI.EegMastrNummer = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.LokationMaStRNummer
            If mI.LokationMaStRNummer = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.VerknuepfungMSStation
            If mI.VerknuepfungMSStation = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.EEGAnlagenschluessel
            intLaenge = Len(Nz(mI.EEGAnlagenschluessel, ""))
            If intLaenge <> 33 Then
                MsgBox "Der Anlagenschlüssel muss 33 Zeichen lang sein, ist aber " & intLaenge & " Zeichen lang", vbInformation, "Bitte korrigieren:"
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.MaLoID
            If mI.MaLoID = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.AbLoID
            If mI.AbLoID = "" Then
                Vorbereitungen = False
                Exit Function
            End If
        Case geSuchmodus.MeLo
            intLaenge = Len(Nz(mI.MeLo, ""))
            If intLaenge <> 33 Then
                MsgBox "Der Zählpunkt muss 33 Zeichen lang sein, ist aber " & intLaenge & " Zeichen lang", vbInformation, "Bitte korrigieren:"
                Vorbereitungen = False
                Exit Function
            End If
    End Select

    Vorbereitungen = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.Vorbereitungen"
    Resume PROC_EXIT

End Function

Public Function FindIDVS_IDGP(lngIDGP As Long) As Long
    ' Comments:
    ' Params  : lngIDGP
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDVS_IDGP(" & lngIDGP & ")", objConn, adOpenStatic
    FindIDVS_IDGP = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDVS_IDGP"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_VerknuepfungMSStation(strVerknuepfungMSStation As String) As Long
    ' Comments:
    ' Params  : strVerknuepfungMSStation
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_VerknuepfungMSStation('" & strVerknuepfungMSStation & "')", objConn, adOpenStatic
    FindIDAnl_VerknuepfungMSStation = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_VerknuepfungMSStation"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_AbLoID(strAbLoID As String) As Long
    ' Comments:
    ' Params  : strAbLoID
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_AbLoID('" & strAbLoID & "')", objConn, adOpenStatic
    FindIDAO_AbLoID = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_AbLoID"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_AnlNr(strAnlNr As String) As Long
    ' Comments:
    ' Params  : strAnlNr
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_AnlNr('" & strAnlNr & "')", objConn, adOpenStatic
    FindIDAO_AnlNr = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_AnlNr"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_EEGAnlagenschluessel(strEEGAnlagenschluessel As String) As Long
    ' Comments:
    ' Params  : strEEGAnlagenschluessel
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_EEGAnlagenschluessel('" & strEEGAnlagenschluessel & "')", objConn, adOpenStatic
    FindIDAO_EEGAnlagenschluessel = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_EEGAnlagenschluessel"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_IDAnl(lngIDAnl As Long) As Long
    ' Comments:
    ' Params  : lngIDAnl
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_IDAnl(" & lngIDAnl & ")", objConn, adOpenStatic
    FindIDAO_IDAnl = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_IDAnl"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_MaLoID(strMaLoID As String) As Long
    ' Comments:
    ' Params  : strMaLoID
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_MaLoID('" & strMaLoID & "')", objConn, adOpenStatic
    FindIDAO_MaLoID = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_MaLoID"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_QMNUM(strQMNUM As String) As Long
    ' Comments:
    ' Params  : strQMNUM
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_QMNUM('" & strQMNUM & "')", objConn, adOpenStatic
    FindIDAnl_QMNUM = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_QMNUM"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_EinheitMaStRNummer(strEinheitMaStRNummer As String) As Long
    ' Comments:
    ' Params  : strEinheitMaStRNummer
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_EinheitMaStRNummer('" & strEinheitMaStRNummer & "')", objConn, adOpenStatic
    FindIDAnl_EinheitMaStRNummer = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_EinheitMaStRNummer"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_EegMastrNummer(strEegMastrNummer As String) As Long
    ' Comments:
    ' Params  : strEegMastrNummer
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_EegMastrNummer('" & strEegMastrNummer & "')", objConn, adOpenStatic
    FindIDAnl_EegMastrNummer = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_EegMastrNummer"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_TRID(strTRID As String) As Long
    ' Comments:
    ' Params  : strTRID
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_TRID('" & strTRID & "')", objConn, adOpenStatic
    FindIDAnl_TRID = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_TRID"
    Resume PROC_EXIT

End Function

Public Function FindIDAnl_SRID(strSRID As String) As Long
    ' Comments:
    ' Params  : strSRID
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAnl_SRID('" & strSRID & "')", objConn, adOpenStatic
    FindIDAnl_SRID = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAnl_SRID"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_LokationMaStRNummer(strLokationMaStRNummer As String) As Long
    ' Comments:
    ' Params  : strLokationMaStRNummer
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_LokationMaStRNummer('" & strLokationMaStRNummer & "')", objConn, adOpenStatic
    FindIDAO_LokationMaStRNummer = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_LokationMaStRNummer"
    Resume PROC_EXIT

End Function

Public Function FindIDAO_MeLo(strMeLo As String) As Long
    ' Comments:
    ' Params  : strMeLo
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Set mRst = New ADODB.Recordset

    mRst.Open "SELECT dbo.fnFindIDAO_MeLo('" & strMeLo & "')", objConn, adOpenStatic
    FindIDAO_MeLo = Nz(mRst.Fields(0).value)
    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FindIDAO_MeLo"
    Resume PROC_EXIT

End Function

Public Sub AnlagenzusammenfassungenOeffnen(lngIDAZ As Long)
    ' Comments:
    ' Params  : lngIDAZ
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add "IDAZ", lngIDAZ
    DoCmd.OpenForm "Anl_Zusammenfassung"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.AnlagenzusammenfassungenOeffnen"
    Resume PROC_EXIT

End Sub

Public Function ErmittleEnergieart(lngIDTA As Long) As String
    ' Comments:
    ' Params  : lngIDTA
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strEnergieartTmp As String
    Dim Rst As ADODB.Recordset
    Set Rst = RstC("SELECT Energieart FROM dbo.Anlagen A JOIN dbo.TechnAnlagen TA ON A.IDAnl = TA.IDAnl JOIN dbo.Energieart E ON A.IDEN = E.IDEN WHERE IDTA = " & lngIDTA)

    If CLng(Rst.RecordCount) <> 0 Then
        strEnergieartTmp = Nz(Rst!Energieart)
    Else
        strEnergieartTmp = ""
    End If

    ErmittleEnergieart = strEnergieartTmp

    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.ErmittleEnergieart"
    Resume PROC_EXIT

End Function

Public Function FilterStichtag(strStichtag As String) As Boolean
    ' Comments:
    ' Params  : strStichtag
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim fBlnTmp As Boolean

    DoCmd.OpenForm "Stichtag_Filter", WindowMode:=acDialog
    If CurrentProject.AllForms("Stichtag_Filter").IsLoaded = True Then
        If CurrentProject.AllForms("Stichtag_Filter").CurrentView = acCurViewFormBrowse Then
            strStichtag = Nz(Forms!Stichtag_Filter!txtStichtag)
            DoCmd.Close acForm, "Stichtag_Filter"
        End If
    End If

    If IsDate(strStichtag) = True Then
        fBlnTmp = True
    ElseIf strStichtag = "" Then
        fBlnTmp = False
    Else
        MsgBox "Das war kein gültiges Datum!", vbInformation, "Report wird abgebrochen!"
        fBlnTmp = False
    End If

    FilterStichtag = fBlnTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.FilterStichtag"
    Resume PROC_EXIT

End Function

Public Function GeschaeftspartnerSuche(pGP As gtypParamsGPSuche) As ADODB.Recordset
    ' Comments:
    ' Params  : pGP
    ' Returns : ADODB.Recordset
    ' Modified:

    Dim Rst As ADODB.Recordset

    On Error GoTo PROC_ERR

    Select Case pGP.modus
        Case gePSuchmodus.IDGP
            Set Rst = RstC("EXEC dbo.gpGeschaeftspartnerSuche @IDGP = " & pGP.IDGP & ", @Suchmodus = 1")
        Case gePSuchmodus.Name1_NichtLeer
            Set Rst = RstC("EXEC dbo.gpGeschaeftspartnerSuche @Name1 = '" & pGP.Name1 & "', @Suchmodus = 2")
        Case gePSuchmodus.Name1_Leer
            Set Rst = RstC("EXEC dbo.gpGeschaeftspartnerSuche @Suchmodus = 3")
        Case gePSuchmodus.GPNummer_NichtLeer
            Set Rst = RstC("EXEC dbo.gpGeschaeftspartnerSuche @GPNummer = '" & pGP.GPNummer & "', @Suchmodus = 4")
        Case gePSuchmodus.GPNummer_Leer
            Set Rst = RstC("EXEC dbo.gpGeschaeftspartnerSuche @Suchmodus = 5")
    End Select

    Set GeschaeftspartnerSuche = Rst

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.GeschaeftspartnerSuche"
    Resume PROC_EXIT
End Function

Public Sub UnterformularAOUebersichtAktualisieren()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    If FormIsLoaded("Test_struktur_E1_ao") Then
        Form_Test_Anlage_TA_Vertrag.Refresh
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.UnterformularAOUebersichtAktualisieren"
    Resume PROC_EXIT

End Sub

Public Function RegexIsMatch(strInput As String, strPattern As String) As Boolean
    ' Comments:
    ' Params  : strInput
    '           strPattern
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim blnIsMatch As Boolean
    strSQL = "SELECT dbo.RegexIsMatch('" & strInput & "', '" & strPattern & "') AS IsMatch;"
    Set mRst = RstC(strSQL)
    blnIsMatch = Nz(mRst!IsMatch)
    mRst.Close
    Set mRst = Nothing

    RegexIsMatch = blnIsMatch

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.RegexIsMatch"
    Resume PROC_EXIT

End Function

Public Function CheckboxAngehakt(cb As CheckBox) As Boolean

    On Error GoTo PROC_ERR

    Dim blnAngehakt As Boolean

    If cb.value = True Then
        blnAngehakt = True
    Else
        blnAngehakt = False
    End If

    CheckboxAngehakt = blnAngehakt

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.CheckboxAngehakt"
    Resume PROC_EXIT

End Function

