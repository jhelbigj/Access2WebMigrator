Attribute VB_Name = "basToolsFrm"
' Module     : basToolsFrm
' Description:
' Procedures : Delete(OtoDelete As geObjToDelete, lngID As Long, Optional RstRueckgabe As ADODB.Recordset) As Boolean
'              GetIDAO(Field As geSuchmodus, strValue As String, lngIDAO As Long, lngReturn_Value As Long)
'              CheckStationKurzExists(strStationKurz As String, lngIDAO As Long, lngReturn_Value As Long)
'              AnschlussobjektOeffnen_Test()
'              AnschlussobjektOeffnen(lngIDAO As Long)
'              test_struktur_E1_AOOeffnen(lngIDAO As Long)
'              Techn_Anlagen_DetailOeffnen(lngIDTA As Long, lngIDAnl As Long)
'              Anlagen_detailOeffnen(lngIDAnl As Long, lngIDVS As Long)
'              KomponentenOeffnen(lngIDKomponente, lngIDTA As Long)
'              GPOeffnen(lngIDGP As Long)
'              UpdateLeistungen(frm As Form, lngIDAnl As Long)
'              Anlagen_GetOne(lngIDAnl As Long) As ADODB.Recordset
'              VerbrauchsstellenAktualisieren(lngIDVS As Long)
'              VerbrauchsstelleOeffnen(lngIDAO As Long, Optional lngIDVS As Long)
'              LeistungAnlageErmitteln(lngIDAnl As Long) As Double
'              PruefungLaengeMeLo(strMeLo As String) As Boolean
'              AnlageschluesselAktualisieren(IDAnl As Long, strMeLo As String)
'              FormularUngebundenMachen(frmFormular As Form)
'              FormIsLoaded(ByVal strFormName As String) As Boolean
'              FormulareAuflisten()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Function Delete(OtoDelete As geObjToDelete, lngID As Long, Optional RstRueckgabe As ADODB.Recordset) As Boolean
    ' Comments:
    ' Params  : OtoDelete
    '           lngID
    '           RstRueckgabe
    ' Returns : Boolean
    ' Modified:

    If cu.lesen Then
        Exit Function
    End If

    Dim intErgebnis As Integer
    Dim strMeldung As String
    Dim cmd As ADODB.Command

    On Error GoTo ObjToDelete_Err

    Set cmd = fCmd("gpDelete")

    Select Case OtoDelete
        Case Anschlussobjekt
            cmd.Parameters("@IDAO") = lngID
            strMeldung = "Das Anschlussobjekt"
        Case Verbrauchsstelle
            cmd.Parameters("@IDVS") = lngID
            strMeldung = "Die Verbrauchsstelle"
        Case Anlage
            cmd.Parameters("@IDAnl") = lngID
            strMeldung = "Die Anlage"
        Case Vertrag
            cmd.Parameters("@IDVertrag") = lngID
            strMeldung = "Der Vertrag"
        Case Vorgang
            cmd.Parameters("@IDVorgang") = lngID
            strMeldung = "Der Vorgang"
        Case geObjToDelete.Geschaeftspartner
            cmd.Parameters("@IDGP") = lngID
            strMeldung = "Der Geschäftspartner"
        Case TechnAnlage
            cmd.Parameters("@IDTA") = lngID
            strMeldung = "Die Technisch Anlage"
        Case Komponente
            cmd.Parameters("@IDKomponente") = lngID
            strMeldung = "Die Komponente"
        Case Zertifikat
            cmd.Parameters("@IDZertifikat") = lngID
            strMeldung = "Das Zertifikat"
        Case Zaehler
            cmd.Parameters("@IDZaehler") = lngID
            strMeldung = "Der Zähler"
        Case Direktvermarktung
            cmd.Parameters("@IDDir") = lngID
            strMeldung = "Der Direktvermarktungs-Datensatz"
        Case Anlagenzusammenfassung
            cmd.Parameters("@IDAZ") = lngID
            strMeldung = "Die Anlagenzusammenfassung"
        Case TechnAnlageAnlagenzusammenfassung
            cmd.Parameters("@IDTAZU") = lngID
            strMeldung = "Diese Zuordnung Techn. Anlage zu Anlagenzusammenfassung"
            Set RstRueckgabe = cmd.Execute
        Case MesspreisprodukteZuVertraegen
            cmd.Parameters("@IDMesspreisprodukteZuVertraegen") = lngID
            strMeldung = "Der Datensatz der Tabelle MesspreisprodukteZuVertraegen"
        'Task-342
        Case ZusatzWind
            cmd.Parameters("@IDZW") = lngID
            strMeldung = "Der ZusatzWind-Datensatz"
    End Select

    If RstRueckgabe Is Nothing Then
        cmd.Execute
    End If
    intErgebnis = cmd.Parameters("@return_value")

    Select Case intErgebnis
        Case 0
            strMeldung = strMeldung & " mit ID " & lngID & " wurde gelöscht!"
        Case -1
            strMeldung = "Es gibt mindestens 1 untergeordnete Verbrauchsstelle"
        Case -2
            strMeldung = "Es gibt mindestens 1 untergeordnete Anlage"
        Case -3
            strMeldung = "Es gibt mindestens 1 zugeordneten Vertrag"
        Case -4
            strMeldung = "Es gibt mindestens 1 untergeordneten Vorgang"
        Case -5
            strMeldung = "Es gibt mindestens 1 untergeordnete Technische Anlage"
        Case -6
            strMeldung = "Es gibt mindestens 1 untergeordneten Hyperlink"
        Case -7
            strMeldung = "Es gibt mindestens 1 untergeordnete Anlage"
        Case -8
            strMeldung = "Es gibt mindestens 1 untergeordneten Vertrag"
        Case -9
            strMeldung = "Es gibt mindestens 1 untergeordnete Komponente"
        Case -10
            strMeldung = "Es gibt mindestens 1 untergeordnetes Zertifikat"
        Case -11
            strMeldung = "Es gibt mindestens 1 untergeordneten Zähler"
        Case -100
            strMeldung = "Es gab einen Fehler beim Löschen des Anschlussobjekts"
    End Select

    If intErgebnis = 0 Then
        MsgBox strMeldung, vbInformation, "Löschen erfolgreich:"
        Delete = True
    Else
        MsgBox strMeldung, vbInformation, "Löschen nicht möglich:"
        Delete = False
    End If

    Exit Function

ObjToDelete_Err:

    MsgBox Err.Number & " " & Err.Description

End Function

Public Sub GetIDAO(Field As geSuchmodus, strValue As String, lngIDAO As Long, lngReturn_Value As Long)
    ' Comments:
    ' Params  : Field
    '           strValue
    '           lngIDAO
    '           lngReturn_Value
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Dim strField As String

    Select Case Field
        Case geSuchmodus.Anlagennummer
            strField = "AnlNr"
        Case geSuchmodus.VerknuepfungMSStation
            strField = "VerknuepfungMSStation"
    End Select

    Set cmd = fCmd("gpGetIDAO")
    cmd.Parameters("@Field") = strField
    cmd.Parameters("@Value") = strValue
    cmd.Execute
    lngReturn_Value = cmd.Parameters("@return_value")
    lngIDAO = Nz(cmd.Parameters("@IDAO"))

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.GetIDAO"
    Resume PROC_EXIT

End Sub

Public Sub CheckStationKurzExists(strStationKurz As String, lngIDAO As Long, lngReturn_Value As Long)
    ' Comments:
    ' Params  : strStationKurz
    '           lngIDAO
    '           lngReturn_Value
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command

    Set cmd = fCmd("gpCheckStationKurzExists")
    cmd.Parameters("@VerknuepfungMSStation") = strStationKurz
    cmd.Execute
    lngReturn_Value = cmd.Parameters("@return_value")
    lngIDAO = Nz(cmd.Parameters("@IDAO"))

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.CheckStationKurzExists"
    Resume PROC_EXIT

End Sub

Public Sub AnschlussobjektOeffnen_Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    AnschlussobjektOeffnen 20

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.AnschlussobjektOeffnen_Test"
    Resume PROC_EXIT

End Sub

Public Sub AnschlussobjektOeffnen(lngIDAO As Long)
    ' Comments:
    ' Params  : lngIDAO
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDAO = 0 Then
        Exit Sub
    End If

    TempVars.Add "IDAO", lngIDAO
    DoCmd.OpenForm "Anschlussobjekt"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.AnschlussobjektOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub test_struktur_E1_AOOeffnen(lngIDAO As Long)
    ' Comments:
    ' Params  : lngIDAO
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDAO = 0 Then
        Exit Sub
    End If

    '
    TempVars.Add "IDAO", lngIDAO
    DoCmd.OpenForm "test_struktur_E1_AO"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.test_struktur_E1_AOOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub Techn_Anlagen_DetailOeffnen(lngIDTA As Long, lngIDAnl As Long)
    ' Comments:
    ' Params  : lngIDTA
    '           lngIDAnl
    ' Modified:

    On Error GoTo PROC_ERR

    Select Case lngIDTA
        Case 0
            If lngIDAnl = 0 Then
                Exit Sub
            End If

            TempVars.Add "IDAnl", lngIDAnl
        Case Else
            TempVars.Add "IDTA", lngIDTA
    End Select

    DoCmd.OpenForm "Techn_Anlagen_detail"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.Techn_Anlagen_DetailOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub Anlagen_detailOeffnen(lngIDAnl As Long, lngIDVS As Long)
    ' Comments:
    ' Params  : lngIDAnl
    '           lngIDVS
    ' Modified:

    On Error GoTo PROC_ERR

    Select Case lngIDAnl
        Case 0
            If lngIDVS = 0 Then
                Exit Sub
            End If

            TempVars.Add "IDVS", lngIDVS

        Case Else

            TempVars.Add "IDAnl", lngIDAnl

    End Select

    DoCmd.OpenForm "Anlagen_detail"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.Anlagen_detailOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub KomponentenOeffnen(lngIDKomponente, lngIDTA As Long)
    ' Comments:
    ' Params  : lngIDKomponente
    '           lngIDTA
    ' Modified:

    On Error GoTo PROC_ERR

    Select Case Nz(lngIDKomponente, 0)
        Case 0
            If lngIDTA = 0 Then
                Exit Sub
            End If

            TempVars.Add "IDTA", lngIDTA

        Case Else

            TempVars.Add "IDKomponente", lngIDKomponente

    End Select

    DoCmd.OpenForm "Komponenten"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.KomponentenOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub GPOeffnen(lngIDGP As Long)
    ' Comments:
    ' Params  : lngIDGP
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDGP <> 0 Then
        TempVars.Add "IDGP", lngIDGP
    Else
        TempVars.Remove "IDGP"
    End If

    DoCmd.OpenForm "Betreiber"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.GPOeffnen"
    Resume PROC_EXIT

End Sub

Public Sub UpdateLeistungen(frm As Form, lngIDAnl As Long)
    ' Comments:
    ' Params  : frm
    '           lngIDAnl
    ' Modified:

    'wird aufgerufen aus Techn_Anlagen_Detail und aus Vorgaenge, so dass Leistung und kWp in Formular Anlagen_detail immer den aktuellen Stand zeigen

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    If lngIDAnl = 0 Then
        Exit Sub
    End If
    Set Rst = objConn.Execute("gpAnlagen_GetOne " & lngIDAnl)
    If Not Rst Is Nothing Then
        If Not Rst.EOF Then
            frm!Leistung = Nz(Rst!Leistung)
            frm!skWp = Nz(Rst!skWp)
        End If
    End If
    Rst.Close
    Set Rst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.UpdateLeistungen"
    Resume PROC_EXIT

End Sub

Function Anlagen_GetOne(lngIDAnl As Long) As ADODB.Recordset
    ' Comments:
    ' Params  : lngIDAnl
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command

    Set cmd = fCmd("gpAnlagen_GetOne")
    cmd.Parameters("@IDAnl") = lngIDAnl

    Set Anlagen_GetOne = cmd.Execute

    Set cmd = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.Anlagen_GetOne"
    Resume PROC_EXIT

End Function

Public Sub VerbrauchsstellenAktualisieren(lngIDVS As Long)
    ' Comments:
    ' Params  : lngIDVS
    ' Modified:

    On Error Resume Next
    Set Form_Verbrauchsstellen!lstAnlagen.Recordset = RstC("EXEC dbo.gpAnlagen_GetByIDVS @IDVS = " & lngIDVS)
End Sub

Public Sub VerbrauchsstelleOeffnen(lngIDAO As Long, Optional lngIDVS As Long)
    ' Comments:
    ' Params  : lngIDAO
    '           lngIDVS
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add "IDVS", lngIDVS
    TempVars.Add "IDAO", lngIDAO

    DoCmd.OpenForm "Verbrauchsstellen"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.VerbrauchsstelleOeffnen"
    Resume PROC_EXIT

End Sub

Public Function LeistungAnlageErmitteln(lngIDAnl As Long) As Double
    ' Comments:
    ' Params  : lngIDAnl
    ' Returns : Double
    ' Modified:

    'ACHTUNG: nur für Status 1 u. 2 wird das berechnet!
    'Intern ruft gpAnlagen_SummeLeistung die Function fSummeLeistungVorgaenge auf!

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Dim rstVorgang As ADODB.Recordset

    Set cmd = fCmd("gpAnlagen_SummeLeistung")
    cmd.Parameters("@IDAnl") = lngIDAnl
    Set rstVorgang = cmd.Execute
    LeistungAnlageErmitteln = Nz(rstVorgang!SummeLeistung, 0)
    rstVorgang.Close
    Set rstVorgang = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.LeistungAnlageErmitteln"
    Resume PROC_EXIT

End Function

Public Function PruefungLaengeMeLo(strMeLo As String) As Boolean
    ' Comments:
    ' Params  : strMeLo
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    If Len(strMeLo) <> 0 And Len(strMeLo) <> 33 Then
        MsgBox "Die Zählpunktbezeichnung muss 33 Zeichen lang sein!", vbInformation, "Länge beträgt " & Len(strMeLo) & " Zeichen statt 33"
        PruefungLaengeMeLo = False
        Exit Function
    End If

    PruefungLaengeMeLo = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.PruefungLaengeMeLo"
    Resume PROC_EXIT

End Function

Public Sub AnlageschluesselAktualisieren(IDAnl As Long, strMeLo As String)
    ' Comments:
    ' Params  : IDAnl
    '           strMeLo
    ' Modified:

    On Error GoTo PROC_ERR

    If MsgBox("Sollen die Anlagenschlüssel in der Technischen Anlage aktualisiert werden?", vbYesNo + vbQuestion + vbDefaultButton2, "Achtung:") = vbYes Then
        objConn.Execute "gpUpdateAnlagenschluesselTA " & IDAnl & ", '" & strMeLo & "'"
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.AnlageschluesselAktualisieren"
    Resume PROC_EXIT

End Sub

Public Sub FormularUngebundenMachen(frmFormular As Form)
    ' Comments:
    ' Params  : frmFormular
    ' Modified:

    On Error GoTo PROC_ERR

    Dim ctl As Control
    Dim Lst As ListBox
    Dim Cbo As ComboBox

    frmFormular.RecordSource = ""
    For Each ctl In frmFormular.Controls
        If ctl.ControlType = acTextBox And ctl.Visible = True Or ctl.ControlType = acListBox And ctl.Visible = True Or ctl.ControlType = acComboBox And ctl.Visible = True Then        '109 Textfeld, 110 Listenfeld; vgl. Held S. 347
            Select Case ctl.ControlType
                Case acTextBox
                    ctl.ControlSource = ""
                Case acListBox
                    Set Lst = ctl
                    Lst.RowSource = ""
                Case acComboBox
                    Set Cbo = ctl
                    '                    Cbo.RowSource = ""
                    Cbo.value = ""
            End Select
        End If
    Next

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.FormularUngebundenMachen"
    Resume PROC_EXIT

End Sub

Public Function FormIsLoaded(ByVal strFormName As String) As Boolean
    ' Comments:
    ' Params  : strFormName
    ' Returns : Boolean
    ' Modified:

    Dim frm As Form
    On Error GoTo errFormIsLoaded

    FormIsLoaded = False

    For Each frm In Application.Forms
        If frm.Name = strFormName Then
            FormIsLoaded = True
            Exit Function
        End If
    Next

    Exit Function

errFormIsLoaded:
End Function

Sub FormulareAuflisten()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim frm As Form

    For Each frm In Application.Forms
        Debug.Print frm.Name
    Next

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm.FormulareAuflisten"
    Resume PROC_EXIT

End Sub

