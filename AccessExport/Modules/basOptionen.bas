Attribute VB_Name = "basOptionen"
' Module     : basOptionen
' Description:
' Procedures : OptionSpeichern_Test()
'              OptionSpeichern(strOptionsname As String, strOptionswert As String, Optional lngIDBenutzer As Long = 1)
'              OptionLesen(strOptionsname As String, Optional lngIDBenutzer As Long, Optional strDefaultWert As String) As String
'              OptionErmittelnOderAnlegen(strOptionsname As String) As Long
'              OptionswertSetzen(lngIDOption As Long, lngIDBenutzer As Long, strOptionswert As String)
'              OptionLoeschen(Optional lngIDOption As Long, Optional strOptionsname As String)
'              OptionswerteIndividuelleLoeschen() As Integer
'              Test()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mRst As ADODB.Recordset
Private mstrSQL As String

Public Sub OptionSpeichern_Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strKID As String
    strKID = "U1276"

    Dim lngIDBenutzer As Long
    Set mRst = objConn.Execute("EXEC dbo.gpBenutzerverwaltung_GetOne @Benutzer = '" & cu.Benutzer & "'")
    lngIDBenutzer = mRst!IDBenutzer
    mRst.Close
    Set mRst = Nothing
    OptionSpeichern "Meine eigene Option!", "Mein eigener Wert!", lngIDBenutzer

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionSpeichern_Test"
    Resume PROC_EXIT

End Sub

Public Sub OptionSpeichern(strOptionsname As String, strOptionswert As String, Optional lngIDBenutzer As Long = 1)
    ' Comments:
    ' Params  : strOptionsname
    '           strOptionswert
    '           lngIDBenutzer
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngIDOption As Long

    lngIDOption = OptionErmittelnOderAnlegen(strOptionsname)
    OptionswertSetzen lngIDOption, lngIDBenutzer, strOptionswert

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionSpeichern"
    Resume PROC_EXIT

End Sub

Public Function OptionLesen(strOptionsname As String, Optional lngIDBenutzer As Long, Optional strDefaultWert As String) As String
    ' Comments:
    ' Params  : strOptionsname
    '           lngIDBenutzer
    '           strDefaultWert
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    mstrSQL = "EXEC dbo.gpOptionLesen @Optionsname = '" & strOptionsname & "', "

    If lngIDBenutzer <> 0 Then
        mstrSQL = mstrSQL & "@IDBenutzer = " & lngIDBenutzer & ", "
    End If
    If Len(strDefaultWert) > 0 Then
        mstrSQL = mstrSQL & "@DefaultWert = '" & strDefaultWert
    End If

    If Right(mstrSQL, 2) = ", " Then
        mstrSQL = Left(mstrSQL, Len(mstrSQL) - 2)
    End If

    Set mRst = RstC(mstrSQL)

    OptionLesen = Nz(mRst!Optionswert)

    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionLesen"
    Resume PROC_EXIT

End Function

Public Function OptionErmittelnOderAnlegen(strOptionsname As String) As Long
    ' Comments:
    ' Params  : strOptionsname
    ' Returns : Long
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command

    Set cmd = fCmd("gpOptionErmittelnOderAnlegen")
    With cmd
        .Parameters("@Optionsname") = strOptionsname
        .Execute
        OptionErmittelnOderAnlegen = Nz(.Parameters("@IDOption"))
    End With
    Set cmd = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionErmittelnOderAnlegen"
    Resume PROC_EXIT

End Function

Private Sub OptionswertSetzen(lngIDOption As Long, lngIDBenutzer As Long, strOptionswert As String)
    ' Comments:
    ' Params  : lngIDOption
    '           lngIDBenutzer
    '           strOptionswert
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command

    Set cmd = fCmd("gpOptionswertSetzen")
    With cmd
        .Parameters("@IDOption") = lngIDOption
        .Parameters("@IDBenutzer") = lngIDBenutzer
        .Parameters("@Optionswert") = strOptionswert
        .Execute
    End With
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionswertSetzen"
    Resume PROC_EXIT

End Sub

Public Sub OptionLoeschen(Optional lngIDOption As Long, Optional strOptionsname As String)
    ' Comments:
    ' Params  : lngIDOption
    '           strOptionsname
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command

    Set cmd = fCmd("gpOptionLoeschen")
    With cmd
        If lngIDOption <> 0 Then
            .Parameters("@IDOption") = lngIDOption
        End If
        If Len(strOptionsname) <> 0 Then
            .Parameters("@Optionsname") = strOptionsname
        End If
        .Execute
    End With
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionLoeschen"
    Resume PROC_EXIT

End Sub

Public Function OptionswerteIndividuelleLoeschen() As Integer
    ' Comments:
    ' Params  :
    ' Returns : Integer
    ' Modified:

    On Error GoTo PROC_ERR

    Dim intRecordsAffected As Integer
    objConn.Execute "EXEC dbo.gpOptionswerteIndividuelleLoeschen", intRecordsAffected
    OptionswerteIndividuelleLoeschen = intRecordsAffected

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.OptionswerteIndividuelleLoeschen"
    Resume PROC_EXIT

End Function

Sub Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    OptionSpeichern "SelectRepEinspeisercube", "SELECT TOP 0 Geschaeftspartner, NameGP, ExtMeLo, ArtEinspeisung, EinspeisungLT, AnschlussobjektVU, Verbrauchstelle, ZusaetzlicheInformationLage, VertragsKto, Vertragsnummer, Produktmerkmal, Anlagennummer, AnlageschluesselBW, AnlagenschluesselEDB, PartneranlagenGehoerenZus, Anmerkungen, Versorgungsszenario, AOPostleitzahl, AOOrt, AOStrasse, AOHausnummer, Verguetungskategorie, Preisbetrag, BetragVariabel, EinspeisungArbeitHTNT, MengeFiktRuecklieferungEigenverbrauch, StromAbzugsmengeHT, KWKGZuschlag, Formaldehydbonus, NaWaRoZuschlag, NaWaRoZuschlagBiogas, NaWaRoZuschlagGuelle, NaWaRoZuschlagLandschaftspflege, Systemdienstleistungsbonus, Technologiezuschlag, TechnologiezuschlagInnovativ, TechnologiezuschlagBis700nm3 FROM dbo.RepEinspeisercube", 1
    OptionSpeichern "SelectRepEinspeisercube", "SELECT TOP 0 Geschaeftspartner, NameGP, ExtMeLo, ArtEinspeisung, EinspeisungLT, AnschlussobjektVU, Verbrauchstelle, ZusaetzlicheInformationLage, VertragsKto, Vertragsnummer, Produktmerkmal, Anlagennummer, AnlageschluesselBW, AnlagenschluesselEDB, PartneranlagenGehoerenZus, Anmerkungen, Versorgungsszenario, AOPostleitzahl, AOOrt, AOStrasse, AOHausnummer, Verguetungskategorie, Preisbetrag, BetragVariabel, EinspeisungArbeitHTNT, MengeFiktRuecklieferungEigenverbrauch, StromAbzugsmengeHT, KWKGZuschlag, Formaldehydbonus, NaWaRoZuschlag, NaWaRoZuschlagBiogas, NaWaRoZuschlagGuelle, NaWaRoZuschlagLandschaftspflege, Systemdienstleistungsbonus, Technologiezuschlag, TechnologiezuschlagInnovativ, TechnologiezuschlagBis700nm3 FROM dbo.RepEinspeisercube", 2
    OptionSpeichern "SelectTechnStammdatenZP", "SELECT TOP 0 Anlage, Anlageschluessel, GueltigAb, GueltigBis, MeLo, TagAb, TagBis, Serviceanbieter, Geschaeftspartner, Nachname, Vorname, Vertragskonto, Vertrag, BuKr, Sp, EinzgDat, AuszgDat, VerbStelle, Anschlussobjekt, Lagezusatz, Straﬂe, HausNr, PLZ, Ort, Ortsteil FROM dbo.RepTechnStammdatenZP", 1
    OptionSpeichern "SelectTechnStammdatenZP", "SELECT TOP 0 Anlage, Anlageschluessel, GueltigAb, GueltigBis, MeLo, TagAb, TagBis, Serviceanbieter, Geschaeftspartner, Nachname, Vorname, Vertragskonto, Vertrag, BuKr, Sp, EinzgDat, AuszgDat, VerbStelle, Anschlussobjekt, Lagezusatz, Straﬂe, HausNr, PLZ, Ort, Ortsteil FROM dbo.RepTechnStammdatenZP", 2
    'SelectRepEinspeisercube As String = "SELECT TOP 0 Geschaeftspartner, NameGP, ExtMeLo, ArtEinspeisung, EinspeisungLT, AnschlussobjektVU, Verbrauchstelle, ZusaetzlicheInformationLage, VertragsKto, Vertragsnummer, Produktmerkmal, Anlagennummer, AnlageschluesselBW, AnlagenschluesselEDB, PartneranlagenGehoerenZus, Anmerkungen, Versorgungsszenario, AOPostleitzahl, AOOrt, AOStrasse, AOHausnummer, Verguetungskategorie, Preisbetrag, BetragVariabel, EinspeisungArbeitHTNT, MengeFiktRuecklieferungEigenverbrauch, StromAbzugsmengeHT, KWKGZuschlag, Formaldehydbonus, NaWaRoZuschlag, NaWaRoZuschlagBiogas, NaWaRoZuschlagGuelle, NaWaRoZuschlagLandschaftspflege, Systemdienstleistungsbonus, Technologiezuschlag, TechnologiezuschlagInnovativ, TechnologiezuschlagBis700nm3 FROM dbo.RepEinspeisercube"
    'Private Const constSelectTechnStammdatenZP As String = "SELECT TOP 0 Anlage, Anlageschluessel, GueltigAb, GueltigBis, MeLo, TagAb, TagBis, Serviceanbieter, Geschaeftspartner, Nachname, Vorname, Vertragskonto, Vertrag, BuKr, Sp, EinzgDat, AuszgDat, VerbStelle, Anschlussobjekt, Lagezusatz, Straﬂe, HausNr, PLZ, Ort, Ortsteil FROM dbo.RepTechnStammdatenZP"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOptionen.Test"
    Resume PROC_EXIT

End Sub

