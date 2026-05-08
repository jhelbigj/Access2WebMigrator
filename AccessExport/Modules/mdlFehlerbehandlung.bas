Attribute VB_Name = "mdlFehlerbehandlung"
' Module     : mdlFehlerbehandlung
' Description:
' Procedures : FehlerAusloesen()
'              Fehlerbehandlung(strModul As String, strRoutine As String, lngZeile As Long, Optional strBemerkungen As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'###amv20131024_120000###

Public Sub FehlerAusloesen()
    ' Comments:
    ' Params  :
    ' Modified:

    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    With qdf
        On Error GoTo Fehler
        .Connect = Standardverbindungszeichenfolge
        .ReturnsRecords = False
        'Erstmal löschen:
        .sql = "DELETE FROM tblWarengruppen WHERE Warengruppe = 'Test'"
        .Execute
        'Erstes Mal anlegen
        .sql = "INSERT INTO tblWarengruppen(Warengruppe) VALUES('Test')"
        .Execute
        'Nochmal anlegen, was Fehler 3022 auslösen soll, da eindeutiger Index auf Feld "Warengruppe"
        .sql = "INSERT INTO tblWarengruppen(Warengruppe) VALUES('Test')"
        .Execute
    End With
Ende:
    Exit Sub
Fehler:
    Fehlerbehandlung "mdlFehlerbehandlung", "FehlerAusloesen", Erl
    Resume Ende
End Sub

Public Function Fehlerbehandlung(strModul As String, strRoutine As String, lngZeile As Long, Optional strBemerkungen As String)
    ' Comments:
    ' Params  : strModul
    '           strRoutine
    '           lngZeile
    '           strBemerkungen
    ' Returns :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim intI As Integer
    Open CurrentProject.Path & "\Fehler.log" For Append As #1
    Print #1, "Datum:              " & Format(Now, "yyyy-mm-dd, hh:nn:ss")
    Print #1, "Datenbankpfad:      " & CurrentDb.Name
    Print #1, "Modul:              " & strModul
    Print #1, "Routine:            " & strRoutine
    Print #1, "Benutzer:           " & CurrentUser()
    Print #1, "Fehlernummer:       " & Err.Number
    Print #1, "Fehlerbeschreibung: " & Err.Description
    If Err.Number = 3146 Then
        Print #1, "  Fehler im Backend-System:"
        For intI = 0 To Errors.count - 1
            Print #1, "  Fehlernummer:       " & Errors(intI).Number
            Print #1, "  Fehlerbeschreibung: " & Errors(intI).Description
            Print #1, "  Quelle:             " & Errors(intI).Source
        Next intI
    End If
    Print #1, "Zeile:              " & lngZeile
    Print #1, "Bemerkungen:        " & strBemerkungen
    Close #1
    Reset
    MsgBox "Es ist ein Fehler aufgetreten. " & vbCrLf & "Weitere Informationen finden Sie in der Datei Fehler.log im Verzeichnis dieser Datenbank."

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlFehlerbehandlung.Fehlerbehandlung"
    Resume PROC_EXIT

End Function

