Attribute VB_Name = "basVertraegeZusatz"
' Module     : basVertraegeZusatz
' Description:
' Procedures : VertragOeffnen(lngIDVertrag As Long)
'              AnlageBearbeiten(lngIDAnlagenZuVertraegen As Long, lngIDAnl As Long, blnBestehend As Boolean) As Boolean
'              BetreiberBearbeiten(Optional lngIDGP As Long)
'              VerguetungskategorienBearbeiten(lngIDVerguetungskategorie As Long)
'              VerguetungskategorienNeu(lngIDVertrag As Long)
'              VerguetungskategorienLoeschen(lngIDVertrag As Long, lngIDVKat As Long, Optional blnMitRueckfrage As Boolean = True)
'              MesspreisprodukteBearbeiten(lngIDVertrag As Long, lngIDMesspreiskategorienZuVertraegen As Long)
'              MesspreisprodukteNeu(lngIDVertrag As Long)
'              MesspreisproduktLoeschen(lngID As Long)
'              DirektvermarktungBearbeiten(lngIDVertrag As Long, lngIDDir As Long)
'              DirektvermarktungLoeschen(lngIDDir As Long)
'              DirektvermarktungNeu(lngIDVertrag As Long)
'              FilterVerguetungskategorien(strVorgangsdatum As String, blnAlle As Boolean)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'Code zu Vertrags-Formular

Public Sub VertragOeffnen(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDVertrag = 0 Then
        Exit Sub
    End If

    TempVars.Add "IDVertrag", lngIDVertrag
    DoCmd.OpenForm "Verträge"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.VertragOeffnen"
    Resume PROC_EXIT

End Sub

Public Function AnlageBearbeiten(lngIDAnlagenZuVertraegen As Long, lngIDAnl As Long, blnBestehend As Boolean) As Boolean
    ' Comments:
    ' Params  : lngIDAnlagenZuVertraegen
    '           lngIDAnl
    '           blnBestehend
    ' Returns : Boolean
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDAnlagenZuVertraegen = 0 And blnBestehend Then
        MsgBox "Bitte wählen Sie zunächst einen Datensatz aus."
        AnlageBearbeiten = False
        Exit Function
    End If

    If FormIsLoaded("Anlagen_detail") Then
        DoCmd.Close acForm, "Anlagen_detail"
    End If

    If blnBestehend Then
        Anlagen_detailOeffnen lngIDAnl:=lngIDAnl, lngIDVS:=0
    Else
        'nur 1 Anlage pro Vertrag ist erlaubt, da 1:N Beziehung!
        If lngIDAnl <> 0 Then
            MsgBox "Es gibt schon eine zugeordnete Anlage für diesen Vertrag!", , "Nur 1 Anlage pro Vertrag möglich"
            AnlageBearbeiten = False
            Exit Function
        End If

        Anlagen_detailOeffnen lngIDAnl:=lngIDAnl, lngIDVS:=0
    End If

    AnlageBearbeiten = True

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.AnlageBearbeiten"
    Resume PROC_EXIT

End Function

Public Sub BetreiberBearbeiten(Optional lngIDGP As Long)
    ' Comments:
    ' Params  : lngIDGP
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDGP = 0 Then
        GPOeffnen lngIDGP:=0
    Else
        If lngIDGP = 0 Then
            MsgBox "Bitte wählen Sie zunächst einen Datensatz aus."
            Exit Sub
        End If

        GPOeffnen lngIDGP
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.BetreiberBearbeiten"
    Resume PROC_EXIT

End Sub

Public Sub VerguetungskategorienBearbeiten(lngIDVerguetungskategorie As Long)
    ' Comments:
    ' Params  : lngIDVerguetungskategorie
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDVerguetungskategorie = 0 Then
        MsgBox "Bitte wählen Sie erst eine Kategorie aus, die ausgetauscht werden soll!"
        Exit Sub
    End If

    'geändert 01/2018
    TempVars.Add "ModusVerguetungskategorie", geModusVerguetungskategorie.Bearbeiten
    TempVars.Add "lngIDVKat", lngIDVerguetungskategorie
    DoCmd.OpenForm "Verguetungskategorien"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.VerguetungskategorienBearbeiten"
    Resume PROC_EXIT

End Sub

Public Sub VerguetungskategorienNeu(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strVorgangsdatum As String
    Dim fBlnAlle As Boolean

    FilterVerguetungskategorien strVorgangsdatum, fBlnAlle

    TempVars.Add "ModusVerguetungskategorie", geModusVerguetungskategorie.NeuAnlegen
    TempVars.Add "GueltigAm", strVorgangsdatum
    TempVars.Add "IDVertrag", lngIDVertrag
    DoCmd.OpenForm "Verguetungskategorien"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.VerguetungskategorienNeu"
    Resume PROC_EXIT

End Sub

Public Sub VerguetungskategorienLoeschen(lngIDVertrag As Long, lngIDVKat As Long, Optional blnMitRueckfrage As Boolean = True)
    ' Comments:
    ' Params  : lngIDVertrag
    '           lngIDVKat
    '           blnMitRueckfrage
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String

    If lngIDVKat <> 0 And blnMitRueckfrage Then
        If MsgBox("Sind Sie sicher, dass diese Kategorie nicht korrekt ist?", vbCritical + vbYesNo + vbDefaultButton2, "Zugeordnete Kategorien bleiben gewöhnlich!") = vbNo Then
            Exit Sub
        End If
    End If

    strSQL = "DELETE dbo.KategorienZuVertraegen WHERE IDVertrag = " & lngIDVertrag & " AND IDVKat = " & lngIDVKat

    objConn.Execute strSQL

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.VerguetungskategorienLoeschen"
    Resume PROC_EXIT

End Sub

Public Sub MesspreisprodukteBearbeiten(lngIDVertrag As Long, lngIDMesspreiskategorienZuVertraegen As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    '           lngIDMesspreiskategorienZuVertraegen
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDMesspreiskategorienZuVertraegen = 0 Then
        MsgBox "Bitte wählen Sie erst ein Messpreisprodukt aus, das ausgetauscht werden soll!"
        Exit Sub
    End If

    TempVars.Add "ModusMesspreisprodukt", geModusMesspreisprodukt.Austauschen
    TempVars.Add "IDVertrag", lngIDVertrag
    TempVars.Add "IDMesspreiskategorienZuVertraegen", lngIDMesspreiskategorienZuVertraegen
    DoCmd.OpenForm "Messpreisprodukte"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.MesspreisprodukteBearbeiten"
    Resume PROC_EXIT

End Sub

Public Sub MesspreisprodukteNeu(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add "ModusMesspreisprodukt", geModusMesspreisprodukt.NeuAnlegen
    TempVars.Add "IDVertrag", lngIDVertrag
    DoCmd.OpenForm "Messpreisprodukte"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.MesspreisprodukteNeu"
    Resume PROC_EXIT

End Sub

Public Sub MesspreisproduktLoeschen(lngID As Long)
    ' Comments:
    ' Params  : lngID
    ' Modified:

    On Error GoTo PROC_ERR

    If lngID <> 0 Then
        If MsgBox("Sind Sie sicher, dass dieses Messpreisprodukt nicht korrekt ist?", vbCritical + vbYesNo + vbDefaultButton2, "Achtung:") = vbNo Then
            Exit Sub
        End If
        Delete MesspreisprodukteZuVertraegen, lngID
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.MesspreisproduktLoeschen"
    Resume PROC_EXIT

End Sub

Public Sub DirektvermarktungBearbeiten(lngIDVertrag As Long, lngIDDir As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    '           lngIDDir
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDDir = 0 Then
        MsgBox "Bitte wählen Sie zunächst eine Zeile für Direktvermarktung aus, die Sie bearbeiten wollen"
        Exit Sub
    End If

    TempVars.Add "IDVertrag", lngIDVertrag
    TempVars.Add "IDDir", lngIDDir

    DoCmd.OpenForm "Direktvermarktung", WindowMode:=acDialog

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.DirektvermarktungBearbeiten"
    Resume PROC_EXIT

End Sub

Public Sub DirektvermarktungLoeschen(lngIDDir As Long)
    ' Comments:
    ' Params  : lngIDDir
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDDir = 0 Then
        MsgBox "Bitte wählen Sie zunächst eine Zeile für Direktvermarktung aus, die Sie löschen wollen"
        Exit Sub
    End If

    Delete Direktvermarktung, lngIDDir

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.DirektvermarktungLoeschen"
    Resume PROC_EXIT

End Sub

Public Sub DirektvermarktungNeu(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:

    On Error GoTo PROC_ERR

    TempVars.Add "IDVertrag", lngIDVertrag

    DoCmd.OpenForm "Direktvermarktung", WindowMode:=acDialog

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.DirektvermarktungNeu"
    Resume PROC_EXIT

End Sub

Public Sub FilterVerguetungskategorien(strVorgangsdatum As String, blnAlle As Boolean)
    ' Comments:
    ' Params  : strVorgangsdatum
    '           blnAlle
    ' Modified:

    On Error GoTo PROC_ERR

    DoCmd.OpenForm "Verguetungskategorien_Filter", WindowMode:=acDialog
    If CurrentProject.AllForms("Verguetungskategorien_Filter").IsLoaded = True Then
        If CurrentProject.AllForms("Verguetungskategorien_Filter").CurrentView = acCurViewFormBrowse Then
            strVorgangsdatum = Nz(Forms!Verguetungskategorien_Filter!txtVorgangsdatum)
            blnAlle = Nz(Forms!Verguetungskategorien_Filter!chkAlle)
            DoCmd.Close acForm, "Verguetungskategorien_Filter"
        End If
    End If

    If strVorgangsdatum <> "" And IsDate(strVorgangsdatum) = False And blnAlle = False Then
        MsgBox "Das war kein gültiges Datum!", vbInformation, "Es werden alle Vergütungskategorien angezeigt!"
        Exit Sub
    ElseIf blnAlle = True Then
        strVorgangsdatum = ""
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.FilterVerguetungskategorien"
    Resume PROC_EXIT

End Sub

Public Sub ZusatzWindBearbeiten(IDVertrag As Long, IDZW As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    '           lngIDZW
    ' Modified:
    'Task-342

    On Error GoTo PROC_ERR

    If IDZW = 0 Then
        MsgBox "Bitte wählen Sie zunächst eine Zeile für ZusatzWind aus, die Sie bearbeiten wollen"
        Exit Sub
    End If

    TempVars.Add "IDVertrag", IDVertrag
    TempVars.Add "IDZW", IDZW

    DoCmd.OpenForm "ZusatzWind", WindowMode:=acDialog

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.ZusatzWindBearbeiten"
    Resume PROC_EXIT

End Sub


Public Sub ZusatzWindLoeschen(lngIDZW As Long)
    ' Comments:
    ' Params  : lngIDZW
    ' Modified:
    'Task-342

    On Error GoTo PROC_ERR

    If lngIDZW = 0 Then
        MsgBox "Bitte wählen Sie zunächst eine Zeile für ZusatzWind aus, die Sie löschen wollen"
        Exit Sub
    End If

    Delete ZusatzWind, lngIDZW

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.ZusatzWindLoeschen"
    Resume PROC_EXIT

End Sub


Public Sub ZusatzWindNeu(lngIDVertrag As Long)
    ' Comments:
    ' Params  : lngIDVertrag
    ' Modified:
    'Task-342
    
    On Error GoTo PROC_ERR

    TempVars.Add "IDZW", Null
    TempVars.Add "IDVertrag", lngIDVertrag

    DoCmd.OpenForm "ZusatzWind", WindowMode:=acDialog

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basVertraegeZusatz.ZusatzWindNeu"
    Resume PROC_EXIT

End Sub

