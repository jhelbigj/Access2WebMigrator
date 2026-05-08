Attribute VB_Name = "basEnBW"
' Module     : basEnBW
' Description:
' Procedures : GueltigkeitspruefungVertragsrelevant(lngIDVertrag As Long) As Boolean
'              DiverseInfosErmitteln()
'              MeldungAnEnBW()
'              ExportEinzelwerte()
'              Listen()
'              ExportTechnAnlagen()
'              ExportVerguetungskategorien()
'              ExportMesspreisprodukte()
'              ExportZaehler()
'              ExportDirektvermarktung()
'              MailErstellen()
'              AbfragenObMailVerschickt(ByRef blnMailVerschickt As Boolean)
'              EnBWMailRestarbeiten()
'              RueckmeldungenVerarbeiten()
'              FehlermeldungAusgeben(strFehlermeldung As String)
'              TransferImportierteWerteSQLServer()
'              EintragInAuftraege()
'              AktuellenAuftragLoeschen()
'              DateiWennVorhandenLoeschen(strDatei As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mCMail As clsMail
Private mI As gtypMailinfos
Private mrstEI As ADODB.Recordset
Private mFso As Scripting.FileSystemObject
Public gEnBWMi As gtypEnBWMailinfos

Private mCExcel As CExcel

Private mCnnEx As ADODB.Connection
Private mstrConnectionString As String

Private mrstWerte As ADODB.Recordset

Public grstBereiche As ADODB.Recordset 'wird verwendet in CExcel, daher Public
Public grstEinzelwerte As ADODB.Recordset 'wird verwendet in CExcel, daher Public
Private mrstTechnAnlagen As ADODB.Recordset
Private mrstVerguetungskategorien As ADODB.Recordset
Private mrstMesspreisprodukte As ADODB.Recordset
Private mrstZaehler As ADODB.Recordset
Private mrstDirektvermarktung As ADODB.Recordset

Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Function GueltigkeitspruefungVertragsrelevant(lngIDVertrag As Long) As Boolean
    ' Comments:
    ' Params  : lngIDVertrag
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Dim fBlnGueltig As Boolean

    Set Rst = RstC("SELECT EnBW.fnIstVertragsrelevant(" & lngIDVertrag & ") AS VertragsrelevantOk") 'evtl. in Einspeiser belassen
    fBlnGueltig = Rst!VertragsrelevantOk
    Rst.Close
    Set Rst = Nothing

    GueltigkeitspruefungVertragsrelevant = fBlnGueltig

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.GueltigkeitspruefungVertragsrelevant"
    Resume PROC_EXIT

End Function

Public Sub DiverseInfosErmitteln()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    gEnBWMi.Benutzer = cu.Benutzer

    gEnBWMi.IDRichtung = 1 '1 = Ausgang, 2 = Eingang

    '1. Dateinamen Excel ermitteln (ohne Pfad)
    Set mrstEI = objConn.Execute("EXEC EnBW.gpExportInfosErmitteln " & gEnBWMi.IDVertrag & ", " & cu.IDBenutzer)
    gEnBWMi.NameExceldatei = Nz(mrstEI!DateinameExcel)

    '2. Pfade ermitteln
    gEnBWMi.PfadVerzSSIS = Nz(mrstEI!PfadVerzSSIS)
    gEnBWMi.Excelvorlage = Nz(mrstEI!Excelvorlage)
    gEnBWMi.PfadVerzSSISArchiv = Nz(mrstEI!PfadVerzSSISArchiv)

    '3. Vollständige Pfade ermitteln
    gEnBWMi.Exceldatei = gEnBWMi.PfadVerzSSIS & gEnBWMi.NameExceldatei

    gEnBWMi.NameExceldateiArchiv = Left(gEnBWMi.NameExceldatei, Len(gEnBWMi.NameExceldatei) - 5) & "_A.xlsx"
    gEnBWMi.ExceldateiArchiv = gEnBWMi.PfadVerzSSISArchiv & gEnBWMi.NameExceldateiArchiv
    gEnBWMi.Empfaenger = Nz(mrstEI!Empfaenger)

    gEnBWMi.IDMesskonzept = mrstEI!IDMesskonzept

    If gEnBWMi.IDMesskonzept = 4 Then
        gEnBWMi.Empfaenger = gEnBWMi.Empfaenger & ";" & Nz(mrstEI!EnBWMailEmpfaengerMesskonzeptKaufm)
    End If

    gEnBWMi.Absender = Nz(mrstEI!Absender)
    
    If gEnBWMi.IDAuftragsart = 14 Then
        gEnBWMi.Body = Nz(mrstEI!EnBWMailtextErweiterung)
    Else
        gEnBWMi.Body = Nz(mrstEI!EnBWMailtext)
    End If

    EintragInAuftraege

    mrstEI.Close
    Set mrstEI = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.DiverseInfosErmitteln"
    Resume PROC_EXIT

End Sub

Public Sub MeldungAnEnBW()
    ' Comments:
    ' Params  :
    ' Modified:

    ' IDMesskonzept = 4 ist Kaufm

    On Error GoTo PROC_ERR

    Set mrstWerte = objConn.Execute("EXEC EnBW.gpExport @IDAuftrag = " & gEnBWMi.IDAuftrag)
    gEnBWMi.Subject = Nz(mrstWerte!MailBetreff)

    Set grstBereiche = mrstWerte.NextRecordset
    Set grstEinzelwerte = mrstWerte.NextRecordset
    Set mrstTechnAnlagen = mrstWerte.NextRecordset
    Set mrstVerguetungskategorien = mrstWerte.NextRecordset
    Set mrstMesspreisprodukte = mrstWerte.NextRecordset
    Set mrstZaehler = mrstWerte.NextRecordset
    Set mrstDirektvermarktung = mrstWerte.NextRecordset
    mrstWerte.Close
    Set mrstWerte = Nothing

    ExportEinzelwerte
    Listen

    MailErstellen

    Dim fBlnMailVerschickt As Boolean
    AbfragenObMailVerschickt fBlnMailVerschickt

    If fBlnMailVerschickt Then
        EnBWMailRestarbeiten
        MsgBox "Der Export ist beendet, Exceldatei liegt im Archiv-Verzeichnis"
    Else
        'Auftrag wieder löschen!
        AktuellenAuftragLoeschen
    End If

    grstBereiche.Close
    Set grstBereiche = Nothing

    grstEinzelwerte.Close
    Set grstEinzelwerte = Nothing

    mrstTechnAnlagen.Close
    Set mrstTechnAnlagen = Nothing

    mrstVerguetungskategorien.Close
    Set mrstVerguetungskategorien = Nothing

    mrstMesspreisprodukte.Close
    Set mrstMesspreisprodukte = Nothing

    mrstZaehler.Close
    Set mrstZaehler = Nothing

    mrstDirektvermarktung.Close
    Set mrstDirektvermarktung = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.MeldungAnEnBW"
    Resume PROC_EXIT

End Sub

Public Sub ExportEinzelwerte()
    ' Comments:
    ' Params  :
    ' Modified:

    '    On Error GoTo ExportEinzelwerte_Err

    On Error GoTo PROC_ERR

    gEnBWMi.IDAnl = Nz(grstEinzelwerte!IDAnl)

    Set mCExcel = New CExcel
    mCExcel.StartExcel fVisible:=False

    DateiWennVorhandenLoeschen gEnBWMi.Exceldatei

    With mCExcel
        .OpenWorkbook gEnBWMi.Excelvorlage, False   'EnBWMi.Exceldatei, fReadOnly:=False
        .AppExcel.WindowState = xlMinimized
        .Visible = True
        DoEvents
        .SaveCurrentDocumentAs gEnBWMi.Exceldatei
        DoEvents
        .BenannteBereicheFuellen
        .ZeilenSpaltenAutoFit "5:5", blnZeilen:=True
        .ZelleMarkieren ("A1")
        .DruckbereichFestlegen ("A1:G64")
        .CloseWorkbook fSave:=True
        DoEvents
    End With

    mCExcel.CloseExcel

    Exit Sub
ExportEinzelwerte_Err:

    MsgBox Err.Number & " " & Err.Description

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportEinzelwerte"
    Resume PROC_EXIT

End Sub

Public Sub Listen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mstrConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & gEnBWMi.Exceldatei & ";Extended Properties='EXCEL 12.0 XML;HDR=YES';"

    Set mCnnEx = New ADODB.Connection
    mCnnEx.ConnectionString = mstrConnectionString
    mCnnEx.Open

    ExportTechnAnlagen
    ExportVerguetungskategorien
    ExportMesspreisprodukte
    ExportZaehler
    ExportDirektvermarktung

    mCnnEx.Close
    Set mCnnEx = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.Listen"
    Resume PROC_EXIT

End Sub

Public Sub ExportTechnAnlagen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strAnlagenschluessel As String
    Dim strLeistungTechnAnlage As String
    Dim strLeistungkWp As String
    Dim strIBDatumAnlagenteil As String
    Dim strHersteller As String
    Dim strHerstellerTyp As String
    Dim strAB_Datum_TA As String
    Dim strBrennstoff As String
    Dim strReferenzertrag As String
    Dim strIDTA As String
    Dim strNabenhoehe As String
    Dim strVBS As String  'Task-330
    Dim strSQL As String

    Do While Not mrstTechnAnlagen.EOF

        With mrstTechnAnlagen
            strAnlagenschluessel = Nz(!Anlagenschluessel)
            strIBDatumAnlagenteil = Nz(![IB-Datum Anlagenteil])
            strLeistungTechnAnlage = Nz(!LeistungTechnAnlage)
            strLeistungkWp = Nz(![Leistung kWp])
            strAB_Datum_TA = Nz(!AB_Datum_TA)
            strBrennstoff = Nz(!Brennstoff)
            strReferenzertrag = Nz(!Referenzertrag)
            strHersteller = Nz(!Hersteller)
            strHerstellerTyp = Nz(!HerstellerTyp)
            strIDTA = Nz(!IDTA)
            strNabenhoehe = Nz(!Nabenhoehe)
            'Task-330
            strVBS = Nz(!vbs)
        End With
        
        'Task-291
        'Task-330
        'Direktes Befüllen der EXCEL Zelle/Bereiche
        strSQL = "INSERT INTO TechnAnlagen (Anlagenschluessel, [IB-Datum Anlagenteil], Hersteller, Hersteller_Typbezeichnung, [Leistung kW], [Leistung kWp], AB_Datum_TA, Brennstoff, Referenzertrag, Nabenhöhe, VBS, IDTA)" & _
                 "VALUES ('" & strAnlagenschluessel & "', '" & strIBDatumAnlagenteil & "', '" & strHersteller & "', '" & strHerstellerTyp & "', '" & strLeistungTechnAnlage & "', '" & strLeistungkWp & "', '" & strAB_Datum_TA & "', '" & strBrennstoff & "', '" & strReferenzertrag & "', '" & strNabenhoehe & "', '" & strVBS & "', '" & strIDTA & "')"
        mCnnEx.Execute strSQL

        mrstTechnAnlagen.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportTechnAnlagen"
    Resume PROC_EXIT

End Sub

Public Sub ExportVerguetungskategorien()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strVerguetungskategorie As String
    Dim strVKatVerguetung As String

    Dim strSQL As String

    Do While Not mrstVerguetungskategorien.EOF

        With mrstVerguetungskategorien
            strVerguetungskategorie = Nz(!Verguetungskategorie)
            strVKatVerguetung = Nz(!VKatVerguetung)
        End With

        strSQL = "INSERT INTO Verguetungskategorien (Vergütungskategorien, [Vergütung (ct/kWh)])" & "VALUES ('" & strVerguetungskategorie & "', '" & strVKatVerguetung & "')"

        mCnnEx.Execute strSQL

        mrstVerguetungskategorien.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportVerguetungskategorien"
    Resume PROC_EXIT

End Sub

Public Sub ExportMesspreisprodukte()
    ' Comments:
    ' Params  :
    ' Modified:

    'Messpreisprodukt    Zählerart

    On Error GoTo PROC_ERR

    Dim strMesspreisprodukt As String
    Dim strZaehlerart As String

    Dim strSQL As String

    Do While Not mrstMesspreisprodukte.EOF

        With mrstMesspreisprodukte
            strMesspreisprodukt = Nz(!Messpreisprodukt)
            strZaehlerart = Nz(!ZaehlerartMP)
        End With

        strSQL = "INSERT INTO Messpreisprodukte(Messpreisprodukt, Zählerart) " & "VALUES ('" & strMesspreisprodukt & "', '" & strZaehlerart & "')"
        mCnnEx.Execute strSQL

        mrstMesspreisprodukte.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportMesspreisprodukte"
    Resume PROC_EXIT

End Sub

Public Sub ExportZaehler()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim strZaehlerart As String
    Dim strZaehlernummer As String
    Dim strEinbaudatum As String
    Dim strMessartZaehler As String
    Dim strMesssystem As String
    Dim strEinbaugrund As String
    Dim strIDTA As String
    Dim strNetzzugangsebene As String
    Dim strIDZaehler As String

    gEnBWMi.AnzahlZaehler = Nz(mrstZaehler!AnzahlZaehler)

    If gEnBWMi.AnzahlZaehler > 8 Then
        MsgBox "Maximale Anzahl der Zähler überschritten! Nicht alle Zähler werden übertragen!", vbInformation, gEnBWMi.AnzahlZaehler & " Zähler vorhanden"
    End If

    Do While Not mrstZaehler.EOF

        With mrstZaehler
            strZaehlerart = Nz(!Zaehlerart)
            strZaehlernummer = Nz(!Zaehlernummer)
            strEinbaudatum = Nz(!Einbaudatum)
            strMessartZaehler = Nz(!MessartZaehler)
            strMesssystem = Nz(!Messsystem)
            strEinbaugrund = Nz(!Einbaugrund)
            strNetzzugangsebene = Nz(!Netzzugangsebene)
            strIDTA = Nz(!IDTA)
            strIDZaehler = Nz(!IDZaehler)
        End With

        strSQL = "INSERT INTO Zaehler(Zaehlerart, Zaehlernummer, Einbaudatum, MessartZaehler, Messsystem, Einbaugrund, [Zugangsebene Messung], IDTA, IDZaehler) " & "VALUES ('" & strZaehlerart & "', '" & strZaehlernummer & "', '" & strEinbaudatum & "', '" & strMessartZaehler & "', '" & strMesssystem & "', '" & strEinbaugrund & "', '" & strNetzzugangsebene & "', '" & strIDTA & "', '" & strIDZaehler & "')"
        mCnnEx.Execute strSQL

        mrstZaehler.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportZaehler"
    Resume PROC_EXIT

End Sub

Public Sub ExportDirektvermarktung()
    ' Comments:
    ' Params  :
    ' Modified:

    'Lieferant   Bilanzkreis Modell  Anteil  Fernsteuerbar   Zusatzleistung
    'DirektvermarktungListe

    On Error GoTo PROC_ERR

    Dim strLieferant As String
    Dim strBilanzkreis As String
    Dim strModell As String
    Dim strAnteil As String
    Dim strFernsteuerbar As String
    Dim strZusatzleistung As String

    Dim strSQL As String

    Do While Not mrstDirektvermarktung.EOF

        With mrstDirektvermarktung
            strLieferant = Nz(!Lieferant)
            strBilanzkreis = Nz(!Bilanzkreis)
            strModell = Nz(!Modell)
            strAnteil = Nz(!Anteil)
            strFernsteuerbar = Nz(!Fernsteuerbar)
            strZusatzleistung = Nz(!Zusatzleistung)
        End With

        strSQL = "INSERT INTO DirektvermarktungListe(Lieferant, Bilanzkreis, Modell, Anteil, Fernsteuerbar, Zusatzleistung) " & "VALUES ('" & strLieferant & "', '" & strBilanzkreis & "', '" & strModell & "', '" & strAnteil & "', '" & strFernsteuerbar & "', '" & strZusatzleistung & "') "
        mCnnEx.Execute strSQL

        mrstDirektvermarktung.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.ExportDirektvermarktung"
    Resume PROC_EXIT

End Sub

Public Sub MailErstellen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mI.Empfaenger = gEnBWMi.Empfaenger
    mI.Absender = gEnBWMi.Absender

    mI.Subject = gEnBWMi.Subject
    mI.Body = gEnBWMi.Body
    mI.Attachments = gEnBWMi.Exceldatei
    mI.Display = True

    Set mCMail = New clsMail
    mCMail.SendMail mI
    Set mCMail = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.MailErstellen"
    Resume PROC_EXIT

End Sub

Public Sub AbfragenObMailVerschickt(ByRef blnMailVerschickt As Boolean)
    ' Comments:
    ' Params  : blnMailVerschickt
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "EnBWMail", DataMode:=acFormAdd, WindowMode:=acDialog
    If CurrentProject.AllForms("EnBWMail").IsLoaded = True Then
        If CurrentProject.AllForms("EnBWMail").CurrentView = acCurViewFormBrowse Then
            Dim bytMailEnBW As Byte
            bytMailEnBW = Forms!EnBWMail!ogrMailEnBW
            If bytMailEnBW = 1 Then
                blnMailVerschickt = True
            Else
                blnMailVerschickt = False
            End If
            DoCmd.Close acForm, "EnBWMail"
        End If
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.AbfragenObMailVerschickt"
    Resume PROC_EXIT

End Sub

Private Sub EnBWMailRestarbeiten()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    DateiWennVorhandenLoeschen gEnBWMi.ExceldateiArchiv

    Set mFso = New FileSystemObject
    mFso.MoveFile gEnBWMi.Exceldatei, gEnBWMi.ExceldateiArchiv
    Set mFso = Nothing

    'Aufragsstatus beim Vertrag auf beauftragst setzen
    'geschieht durch einen Trigger auf Tabelle Auftraege (trAuftraegeIns), der auch prüft, ob die Auftragsart vertagsrelevant ist!

    'Wenn Vertragsformular geöffnet ist, dort die Anzeige aktualisieren (siehe Trigger )
    If FormIsLoaded("Verträge") Then
        Set mrstEI = RstC("SELECT dbo.fnVertrag_GetAuftragsstatus(" & gEnBWMi.IDVertrag & ") AS Auftragsstatus")
        Form_Verträge!Auftragsstatus = Nz(mrstEI!Auftragsstatus)
        mrstEI.Close
        Set mrstEI = Nothing
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.EnBWMailRestarbeiten"
    Resume PROC_EXIT

End Sub

Public Sub RueckmeldungenVerarbeiten()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim datei As Scripting.file
    Dim VerzeichnisImportExcel As Scripting.Folder
    Dim lngReturnValue As Long
    Dim lngBenutzerID As Long

    'Mauszeiger

    lngBenutzerID = cu.IDBenutzer

    '    On Error GoTo RueckmeldungenVerarbeiten_Err

    gEnBWMi.IDRichtung = 2 'Rückmeldung
    gEnBWMi.PfadVerzSSIS = CStr(OptionLesen("PfadDateienEnBWDatenaustausch", lngBenutzerID))
    gEnBWMi.PfadVerzSSISArchiv = CStr(OptionLesen("PfadDateienEnBWDatenaustauschArchiv", lngBenutzerID))
    gEnBWMi.PfadVerzImportExcel = CStr(OptionLesen("PfadDateienEnBWImportExcel", lngBenutzerID))

    Set mFso = New Scripting.FileSystemObject
    Set VerzeichnisImportExcel = mFso.GetFolder(gEnBWMi.PfadVerzImportExcel)

    For Each datei In VerzeichnisImportExcel.Files
        If InStr(datei.Path, "~$") <> 0 Then
            Debug.Print datei.Path
            mFso.DeleteFile datei.Path, Force:=True
        End If
    Next

    Set mCExcel = New CExcel
    mCExcel.StartExcel fVisible:=False

    For Each datei In VerzeichnisImportExcel.Files
        With mCExcel
            If Right(datei.Path, 4) <> "xlsx" Then
                'keine Exceldatei
                MsgBox "Im Verzeichnis Import_Excel dürfen nur Excel-Dateien (Format .xlsx) liegen", vbInformation, "Import wird abgebrochen"
                mCExcel.CloseExcel
                Set mCExcel = Nothing
                Set mFso = Nothing
                Exit Sub
            End If

            gEnBWMi.Exceldatei = datei.Path
            gEnBWMi.NameExceldatei = GetNameFromFile(gEnBWMi.Exceldatei) 'mCExcel.MappeAnBenanntemBereichIdentifizieren(strBenannterBereich:="Abrechnungsart")

            .OpenWorkbook gEnBWMi.Exceldatei, fReadOnly:=False
            .AppExcel.WindowState = xlMinimized
            .Visible = True

            .ArtImportBestimmen gEnBWMi.IDEnBWTransfer

            If gEnBWMi.IDEnBWTransfer <> -1 Then '-1 bedeutet, es ist eine unbekannte Importmappe
                Set grstBereiche = RstC("EXEC EnBW.gpBenannteBereiche_GetAll @IDEnBWTransfer = " & gEnBWMi.IDEnBWTransfer)

                gEnBWMi.UniqueID = GetUniqueidentifier
                .ExcelwerteAuslesen grstBereiche

                'die gesamte Gültigkeitsprüfung läuft hier auf SQL Server!
                TransferImportierteWerteSQLServer

                If gEnBWMi.Fehlermeldung <> "" Then
                    FehlermeldungAusgeben gEnBWMi.Fehlermeldung
                    mCExcel.CloseWorkbook fSave:=False
                    mCExcel.CloseExcel
                    Set mCExcel = Nothing
                    Exit Sub
                End If

                If lngReturnValue = 0 Then

                    gEnBWMi.NameExceldateiArchiv = Left(gEnBWMi.NameExceldatei, Len(gEnBWMi.NameExceldatei) - 5) & "_R.xlsx"
                    gEnBWMi.ExceldateiArchiv = gEnBWMi.PfadVerzSSISArchiv & gEnBWMi.NameExceldateiArchiv

                    If mFso.FileExists(gEnBWMi.ExceldateiArchiv) Then
                        If MsgBox("Diese Datei wurde schon importiert, und die Datei " & vbCrLf & vbCrLf & gEnBWMi.NameExceldateiArchiv & vbCrLf & vbCrLf & "existiert bereits im Archiv." & "Erneut importieren und vorhandene Mappe überschreiben?", vbQuestion + vbYesNo, "Achtung:") = vbYes Then
                            'schon bestehende datei löschen
                            mFso.DeleteFile (gEnBWMi.ExceldateiArchiv)
                        End If
                    End If

                    .ZelleMarkieren ("A1")
                    .SaveCurrentDocumentAs gEnBWMi.ExceldateiArchiv
                    DoEvents
                    EintragInAuftraege
                    MsgBox "Import " & gEnBWMi.NameExceldatei & " erfolgreich!"
                Else
                    gEnBWMi.MindestensEineImportdateiIstFehlerhaft = True

                    .ZelleMarkieren ("A1")

                    'fehlerhafte Datei soll erstmal im gleichen Verzeichnis bleiben, mit einem "_F" hinten im Namen
                    gEnBWMi.NameExceldateiFehlerhaft = Left(gEnBWMi.NameExceldatei, Len(gEnBWMi.NameExceldatei) - 5) & "_F.xlsx"
                    gEnBWMi.ExceldateiFehlerhaft = gEnBWMi.PfadVerzImportExcel & gEnBWMi.NameExceldateiFehlerhaft

                    .SaveCurrentDocumentAs gEnBWMi.ExceldateiFehlerhaft
                End If

                mFso.DeleteFile gEnBWMi.Exceldatei
                mCExcel.CloseWorkbook fSave:=False
            Else
                MsgBox "Keine korrekte Importdatei: '" & gEnBWMi.Exceldatei & "'!", vbInformation, "Import nicht möglich:"
                mCExcel.CloseWorkbook fSave:=False
            End If
        End With
    Next

    DoEvents
    mCExcel.CloseExcel
    Set mCExcel = Nothing

    If gEnBWMi.MindestensEineImportdateiIstFehlerhaft = True Then 'Variable wieder zurücksetzen!
        MsgBox "Mindestens eine Impotdatei ist fehlerhaft", vbInformation, "Achtung:"
    End If

    Exit Sub

RueckmeldungenVerarbeiten_Err:

    If Not mFso Is Nothing Then
        Set mFso = Nothing
    End If

    If Not mCExcel Is Nothing Then
        Set mCExcel = Nothing
    End If

    MsgBox Err.Number & " " & Err.Description

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.RueckmeldungenVerarbeiten"
    Resume PROC_EXIT

End Sub

Private Sub FehlermeldungAusgeben(strFehlermeldung As String)
    ' Comments:
    ' Params  : strFehlermeldung
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox strFehlermeldung, vbInformation, "Import Excelmappe '" & gEnBWMi.NameExceldatei & "' nicht möglich:"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.FehlermeldungAusgeben"
    Resume PROC_EXIT

End Sub

Public Sub TransferImportierteWerteSQLServer()
    ' Comments:
    ' Params  :
    ' Modified:

    '   hier findet auch eine Gültigkeitsprüfung statt!
    '   @Fehlermeldung NVARCHAR(500) OUTPUT ,
    '   @IDVertragLetzterImport INT OUTPUT ,
    '   @IDAuftragsart INT OUTPUT

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim Rst As ADODB.Recordset

    strSQL = "EXEC EnBW.gpImport_Rueckmeldungen @UniqueID = '" & gEnBWMi.UniqueID & "'"
    Set Rst = objConn.Execute(strSQL)

    gEnBWMi.Fehlermeldung = Nz(Rst!Fehlermeldung)
    gEnBWMi.IDVertrag = Nz(Rst!IDVertrag)
    gEnBWMi.IDAuftragsart = Nz(Rst!IDAuftragsart)

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.TransferImportierteWerteSQLServer"
    Resume PROC_EXIT

End Sub

Private Sub EintragInAuftraege()
    ' Comments:
    ' Params  :
    ' Modified:

    'wird nur für Auftrag und Rückmeldung verwendet

    On Error GoTo PROC_ERR

    Dim cmd As ADODB.Command
    Set cmd = fCmd("gpAuftraege_Insert")

    With cmd.Parameters
        .Item("@IDVertrag") = gEnBWMi.IDVertrag
        If gEnBWMi.IDAuftragsart <> 0 Then
            .Item("@IDAuftragsart") = gEnBWMi.IDAuftragsart
        ElseIf gEnBWMi.Auftragsart <> "" Then
            .Item("@Auftragsart") = gEnBWMi.Auftragsart
        End If
        .Item("@IDRichtung") = gEnBWMi.IDRichtung
        .Item("@Exceldatei") = gEnBWMi.ExceldateiArchiv
    End With

    cmd.Execute
    gEnBWMi.IDAuftrag = cmd.Parameters("@IDAuftrag")
    Set cmd = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.EintragInAuftraege"
    Resume PROC_EXIT

End Sub

Public Sub AktuellenAuftragLoeschen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute "gpAuftraege_Delete @IDAuftrag = " & gEnBWMi.IDAuftrag

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.AktuellenAuftragLoeschen"
    Resume PROC_EXIT

End Sub

Public Sub DateiWennVorhandenLoeschen(strDatei As String)
    ' Comments:
    ' Params  : strDatei
    ' Modified:

    On Error GoTo PROC_ERR

    Set mFso = New FileSystemObject
    If mFso.FileExists(strDatei) Then
        mFso.DeleteFile strDatei, Force:=True
    End If
    Set mFso = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basEnBW.DateiWennVorhandenLoeschen"
    Resume PROC_EXIT

End Sub

