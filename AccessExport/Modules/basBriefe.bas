Attribute VB_Name = "basBriefe"
' Module     : basBriefe
' Description:
' Procedures : BriefBestandserhebung(lngIDVertrag As Long)
'              BriefStromerzeugungsanlageVorbereitung() As Boolean
'              Briefvorlage(b As geArtBrief, strUser As String) As String
'              Gueltigkeitspruefung(Optional blnBestandserhebung As Boolean) As Boolean
'              BriefBestandserhebungErzeugen()
'              WordVorbereitung()
'              WordAbschluss()
'              AnschriftDatumEintragen()
'              StammdatenEintragen()
'              ErsteZeileAdressfeld(D As gtypBriefdaten) As String
'              Name1Name2Zusammengesetzt(strName1 As String, strName2 As String) As String
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public gWdApp As Word.Application
Private mWdDoc As Word.Document
Private mRng As Word.Range
Private mD As gtypBriefdaten
Private mrstDaten As ADODB.Recordset

Private mlngIDVertrag As Long

Public gfBlnPfadeBG As Boolean

Public Sub BriefBestandserhebung(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:

    On Error GoTo PROC_ERR

    mlngIDVertrag = lngIDVertrag
    If BriefStromerzeugungsanlageVorbereitung = True Then
        BriefBestandserhebungErzeugen
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.BriefBestandserhebung"
    Resume PROC_EXIT

End Sub

Public Function BriefStromerzeugungsanlageVorbereitung() As Boolean
    ' Comments:
    ' Params  :
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Set mrstDaten = RstC("SELECT * FROM dbo.fnBriefdaten_Bestandserhebung(" & mlngIDVertrag & ")")

    If mrstDaten.EOF Then
        mrstDaten.Close
        Set mrstDaten = Nothing
        Exit Function
    End If

    mD.BriefArt = geArtBrief.Bestandserhebung  'für die Version mit 1 Dokument
    mD.Vorlagenpfad = Briefvorlage(mD.BriefArt, GetUserName)

    With mrstDaten

        mD.Name1 = Nz(!Name1, "")
        mD.Name2 = Nz(!Name2, "")
        mD.Briefanrede = Nz(!Briefanrede, "")
        mD.Energieart = Nz(!Energieart, "")
        mD.Straße = Nz(!Strasse, "")
        mD.HausNr = Nz(!HausNr, "")
        mD.PLZ = Nz(!PLZ, "")
        mD.Ort = Nz(!Ort, "")
        mD.PLZPostfach = Nz(!PLZPostfach, "")
        mD.Postfach = Nz(!Postfach, "")

        mD.Referenznummer = Nz(!Referenznummer)
        mD.Anlagestandort = Nz(!Anlagestandort)
        mD.AOOrt = Nz(!AOOrt)
        mD.Netzzugangsebene = Nz(!Netzzugangsebene)
        mD.Messspannung = Replace(Nz(!Messspannung), ".", ",")
        mD.Inbetriebnahme = Nz(!Inbetriebnahme)
        mD.Leistung = Replace(Nz(!Leistung), ".", ",")
        mD.Trafoverluste = Nz(!Trafoverluste)
        mD.Abrechnungsart = Nz(!Abrechnungsart)
        mD.AnlagenbetreiberName = Nz(!AnlagenbetreiberName)
        mD.AnlagenbetreiberAnschrift_1 = Nz(!AnlagenbetreiberAnschrift_1)
        mD.AnlagenbetreiberAnschrift_2 = Nz(!AnlagenbetreiberAnschrift_2)
        mD.Kontoverbindung_1 = Nz(!Kontoverbindung_1)
        mD.Kontoverbindung_2 = Nz(!Kontoverbindung_2)
        mD.Kontoverbindung_3 = Nz(!Kontoverbindung_3)
        mD.IBAN = Nz(!IBAN)
        mD.BIC = Nz(!BIC)
        mD.Umsatzsteuerpflichtig = Nz(!Umsatzsteuerpflichtig)
        mD.UStNummer = Nz(!UStNummer)
        mD.AnmeldungBundesnetzagentur = Nz(!AnmeldungBundesnetzagentur)
        mD.BNetzANummer = Nz(!BNetzANummer)

        mD.EEGUmlage = Nz(!EEGUmlage)
        mD.EEGStatus = Nz(!EEGStatus)
        mD.Batteriespeicher = Nz(!Batteriespeicher)

        mD.TelNr = Nz(!TelNr)
        mD.eMail = Nz(!eMail)
    End With

    If Gueltigkeitspruefung(True) = True Then
        BriefStromerzeugungsanlageVorbereitung = True
    Else
        BriefStromerzeugungsanlageVorbereitung = False
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.BriefStromerzeugungsanlageVorbereitung"
    Resume PROC_EXIT

End Function

Public Function Briefvorlage(b As geArtBrief, strUser As String) As String
    ' Comments:
    ' Params  : b
    '           strUser
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strOptionsname As String
    Dim strVorlageTmp As String

    Dim lngIntBenutzerID As Long

    If InStr(strUser, "Greiner") = 0 And InStr(strUser, "BG") = 0 And InStr(strUser, "Bodo") = 0 Then
        lngIntBenutzerID = 1
    Else
        lngIntBenutzerID = 2
    End If

    Select Case b
        Case geArtBrief.Eingangsbestaetigung
            strOptionsname = "Briefvorlage_Eingangsbestätigung"
        Case geArtBrief.ZusageBis15KW
            strOptionsname = "Briefvorlage_ZusageBis15KW"
        Case geArtBrief.Brief_3
            strOptionsname = "Briefvorlage_ZusageÜber15KW"
        Case geArtBrief.Bestandserhebung
            strOptionsname = "Briefvorlage_Bestandserhebung"            'f. Version mit 1 Dokument
        Case geArtBrief.AnschreibenBestandserhebung
            strOptionsname = "Briefvorlage_Anschreiben_Bestandserhebung" 'f. Version mit 2 Dokumenten
        Case geArtBrief.DatenblattBestandserhebung
            strOptionsname = "Briefvorlage_Datenblatt_Bestandserhebung"  'f. Version mit 2 Dokumenten
    End Select

    strVorlageTmp = OptionLesen(strOptionsname, lngIntBenutzerID)

    Briefvorlage = strVorlageTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.Briefvorlage"
    Resume PROC_EXIT

End Function

Private Function Gueltigkeitspruefung(Optional blnBestandserhebung As Boolean) As Boolean
    ' Comments:
    ' Params  : blnBestandserhebung
    ' Returns : Boolean
    ' Modified:

    On Error GoTo Gueltigkeitspruefung_Err

    '1. GP prüfen
    If mD.Name1 = "" Or mD.PLZ = "" Or mD.Ort = "" Then
        MsgBox "Daten zum Geschäftspartner sind unvollständig oder nicht angelegt", vbInformation, "Brief generieren nicht möglich:"
        Gueltigkeitspruefung = False
        Exit Function
        
        'Auf "01" gesetzt, damit nie t´Treffer ermittelt werden - Briefabrede wird nicht mehr verwendet Söt
    ElseIf mD.Briefanrede = "012" Then
        If MsgBox("Die Briefanrede fehlt beim Geschäftspartner! Wollen Sie 'Sehr geehrte Damen und Herren' verwenden?", vbInformation + vbYesNo, "Brief generieren nicht möglich:") = vbYes Then
            mD.Briefanrede = "Sehr geehrte Damen und Herren"
        Else
            Gueltigkeitspruefung = False
            Exit Function
        End If
    End If

    If mD.PLZ = "" Or mD.Ort = "" Then
        If mD.PLZPostfach = "" Or mD.Postfach = "" Or mD.Ort = "" Then
            MsgBox "Unvollständige Anlage: Entweder müssen" & vbCrLf & "PLZ und Ort eingetragen sein" & vbCrLf & "oder" & vbCrLf & "PLZPostfach, Postfach und Ort", vbInformation, "Brief generieren nicht möglich:"
            Gueltigkeitspruefung = False
            Exit Function
        Else
            mD.GPArt = geArtGP.Postfach
        End If
    Else
        mD.GPArt = geArtGP.Straße
    End If

    If blnBestandserhebung Then
        Gueltigkeitspruefung = True
        Exit Function
    End If

    '2. AO prüfen
    If mD.AOStraße = "" Or mD.AOPLZ = "" Or mD.AOOrt = "" Then
        If mD.AOGemarkung = "" Then
            MsgBox "Unvollständiges Anschlussobjekt: Entweder müssen" & vbCrLf & "Straße, PLZ und Ort eingetragen sein" & vbCrLf & "oder die Gemarkung", vbInformation, "Brief generieren nicht möglich:"
            Gueltigkeitspruefung = False
            Exit Function
        Else
            mD.AOArt = geArtAO.AOGemarkung
        End If
    Else
        mD.AOArt = geArtAO.AOStraße
    End If

    'Prüfen, ob Vorlagenpfad existiert
    If DoesFileExist(mD.Vorlagenpfad) = False Then
        MsgBox "Die angegebene Vorlage " & mD.Vorlagenpfad & " existiert nicht!", vbInformation, "Brief generieren nicht möglich:"
        Gueltigkeitspruefung = False
        Exit Function
    End If

    Gueltigkeitspruefung = True

    Exit Function

Gueltigkeitspruefung_Err:

    MsgBox Err.Number & " " & Err.Description

End Function

Public Sub BriefBestandserhebungErzeugen()
    ' Comments:
    ' Params  :
    ' Modified:

    '    On Error GoTo BriefBestandserhebungErzeugen_Err

    On Error GoTo PROC_ERR

    WordVorbereitung
    AnschriftDatumEintragen
    StammdatenEintragen
    WordAbschluss

    Exit Sub

BriefBestandserhebungErzeugen_Err:

    MsgBox Err.Number & " " & Err.Description

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.BriefBestandserhebungErzeugen"
    Resume PROC_EXIT

End Sub

Private Sub WordVorbereitung()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Set gWdApp = GetOfficeApp("Word")
    If gWdApp Is Nothing Then
        Set gWdApp = New Word.Application
    End If
    gWdApp.Visible = True
    '    WdApp.ScreenUpdating = False
    Set mWdDoc = gWdApp.Documents.Add(Template:=mD.Vorlagenpfad)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.WordVorbereitung"
    Resume PROC_EXIT

End Sub

Private Sub WordAbschluss()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    gWdApp.ScreenUpdating = True
    Set mRng = Nothing
    Set mWdDoc = Nothing
    Set gWdApp = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.WordAbschluss"
    Resume PROC_EXIT

End Sub

Private Sub AnschriftDatumEintragen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strVollerName As String
    strVollerName = ErsteZeileAdressfeld(mD)

    mWdDoc.Bookmarks("Adrfeld").Select

    With gWdApp.Selection
        .TypeText Text:=strVollerName
        .TypeParagraph

        If mD.GPArt = geArtGP.Straße Then
            '13.12.11 Sonderfall berücksichtigen: Straße leer
            If mD.Straße <> "" Then
                .TypeText Text:=mD.Straße & " " & mD.HausNr
            End If
            .TypeParagraph
            .TypeText Text:=mD.PLZ & " " & mD.Ort

        ElseIf mD.GPArt = geArtGP.Postfach Then

            .TypeText Text:=mD.Postfach
            .TypeParagraph
            .TypeText Text:=mD.PLZPostfach & " " & mD.Ort
        End If

    End With

    Set mRng = mWdDoc.Bookmarks("Datum").Range
    mRng.Text = FormatDateTime(Date, vbShortDate)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.AnschriftDatumEintragen"
    Resume PROC_EXIT

End Sub

'für BriefBestandserhebungErzeugen
Private Sub StammdatenEintragen()
    ' Comments:
    ' Params  :
    ' Modified:

    'neu 14.02.17: EMail, TelNr (abhängig ob RLM oder nicht)

    On Error GoTo PROC_ERR

    'Felder deaktiviert wg. neum Text 11.2023 Söt
    
    'Set mRng = mWdDoc.Bookmarks("TelNr").Range
    'mRng.Text = mD.TelNr

    'Set mRng = mWdDoc.Bookmarks("EMail").Range
    'mRng.Text = mD.eMail

    Set mRng = mWdDoc.Bookmarks("Referenznummer").Range
    mRng.Text = mD.Referenznummer

    Set mRng = mWdDoc.Bookmarks("Anlagestandort").Range
    mRng.Text = mD.Anlagestandort

    Set mRng = mWdDoc.Bookmarks("Netzzugangsebene").Range
    mRng.Text = mD.Netzzugangsebene

    Set mRng = mWdDoc.Bookmarks("Messspannung").Range
    mRng.Text = mD.Messspannung

    Set mRng = mWdDoc.Bookmarks("Inbetriebnahme").Range
    mRng.Text = mD.Inbetriebnahme

    Set mRng = mWdDoc.Bookmarks("Leistung").Range
    mRng.Text = mD.Leistung

    Set mRng = mWdDoc.Bookmarks("Trafoverluste").Range
    mRng.Text = mD.Trafoverluste

    Set mRng = mWdDoc.Bookmarks("Abrechnungsart").Range
    mRng.Text = mD.Abrechnungsart

    Set mRng = mWdDoc.Bookmarks("AnlagenbetreiberName").Range
    mRng.Text = mD.AnlagenbetreiberName

    Set mRng = mWdDoc.Bookmarks("AnlagenbetreiberAnschrift_1").Range
    mRng.Text = mD.AnlagenbetreiberAnschrift_1

    Set mRng = mWdDoc.Bookmarks("AnlagenbetreiberAnschrift_2").Range
    mRng.Text = mD.AnlagenbetreiberAnschrift_2

    Set mRng = mWdDoc.Bookmarks("Kontoverbindung_1").Range
    mRng.Text = mD.Kontoverbindung_1

    Set mRng = mWdDoc.Bookmarks("Kontoverbindung_2").Range
    mRng.Text = mD.Kontoverbindung_2

    Set mRng = mWdDoc.Bookmarks("Kontoverbindung_3").Range
    mRng.Text = mD.Kontoverbindung_3

    Set mRng = mWdDoc.Bookmarks("IBAN").Range
    mRng.Text = mD.IBAN

    Set mRng = mWdDoc.Bookmarks("BIC").Range
    mRng.Text = mD.BIC

    Set mRng = mWdDoc.Bookmarks("Umsatzsteuerpflichtig").Range
    mRng.Text = mD.Umsatzsteuerpflichtig

    Set mRng = mWdDoc.Bookmarks("UStNummer").Range
    mRng.Text = mD.UStNummer

    Set mRng = mWdDoc.Bookmarks("AnmeldungBundesnetzagentur").Range
    mRng.Text = mD.AnmeldungBundesnetzagentur

    Set mRng = mWdDoc.Bookmarks("BNetzANummer").Range
    mRng.Text = mD.BNetzANummer

    Set mRng = mWdDoc.Bookmarks("EEGUmlage").Range
    mRng.Text = mD.EEGUmlage

    Set mRng = mWdDoc.Bookmarks("EEGStatus").Range
    mRng.Text = mD.EEGStatus

    Set mRng = mWdDoc.Bookmarks("Batteriespeicher").Range
    mRng.Text = mD.Batteriespeicher

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.StammdatenEintragen"
    Resume PROC_EXIT

End Sub

Private Function ErsteZeileAdressfeld(D As gtypBriefdaten) As String
    ' Comments:
    ' Params  : D
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strTmp As String

    strTmp = Name1Name2Zusammengesetzt(D.Name1, D.Name2)
    
    '+++++++++++++Geändert/Auskommentiert ohne Anrede 07.11.2023 Söt
    
    'Select Case D.Briefanrede
     '   Case "Sehr geehrter Herr"
      '      strTmp = "Herrn " & strTmp
       ' Case "Sehr geehrte Frau"
        '    strTmp = "Frau " & strTmp
    'End Select

    ErsteZeileAdressfeld = strTmp

    


PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.ErsteZeileAdressfeld"
    Resume PROC_EXIT

End Function

Private Function Name1Name2Zusammengesetzt(strName1 As String, strName2 As String) As String
    ' Comments:
    ' Params  : strName1
    '           strName2
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strTmp As String

    If Len(strName2) > 0 Then
        strTmp = strName2 & " " & strName1
    Else
        strTmp = strName1
    End If

    Name1Name2Zusammengesetzt = strTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBriefe.Name1Name2Zusammengesetzt"
    Resume PROC_EXIT

End Function

