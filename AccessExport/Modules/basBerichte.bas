Attribute VB_Name = "basBerichte"
Option Compare Database
Option Explicit

Private objExcel As Excel.Application
Private strExcelvorlage As String

Public Sub AuswertungNachZeitraum(strDatAb As String, strDatBis As String, strArtAuswertung As String)
    Dim strSQL As String
    Dim objRst As ADODB.Recordset
    
    On Error GoTo AuswertungNachZeitraum_Err

    DoCmd.Hourglass True
    
    strSQL = "EXEC bi.gpTabellenAktualisierenNew;"
    objConn.Execute strSQL
    strSQL = "EXEC bi.gpAuswertungNachZeitraumNew @DatAb = '" & strDatAb & "', @DatBis = '" & strDatBis & "', @ArtAuswertung = '" & strArtAuswertung & "', @Benutzer = '" & cu.Benutzer & "'"
    objConn.Execute strSQL
    BerichtTransferieren strArtAuswertung

    DoCmd.Hourglass False

    Exit Sub
    
AuswertungNachZeitraum_Err:
    MsgBox Err.Number & " " & Err.Description
    DoCmd.Hourglass False
End Sub

Public Sub AuswertungDvUndDvBestand(strStichtag As String, strArtAuswertung As String)
    Dim strSQL As String
        
    On Error GoTo AuswertungNachZeitraum
    
    DoCmd.Hourglass True
    
    SysCmd acSysCmdSetStatus, "Aktualisierung der Daten - gestartet"
    strSQL = "EXEC bi.gpTabellenAktualisierenNew"
    objConn.Execute strSQL
    
    SysCmd acSysCmdSetStatus, "Aktualisierung der Daten - erledigt."
    If strArtAuswertung = "Anlagenbestand" Then
        strSQL = "EXEC bi.gpAuswertungDv @Stichtag = '" & strStichtag & "', @direktvermarktung = -1"
    Else
        strSQL = "EXEC bi.gpAuswertungDv @Stichtag = '" & strStichtag & "'"
    End If
    
    'MsgBox strSQL
    
    SysCmd acSysCmdSetStatus, "Starte Auswertung der Daten ..." & strSQL
    objConn.Execute strSQL
    
    SysCmd acSysCmdSetStatus, "Auswertung der Daten - erledigt. Erstelle Bericht ..."
    
    BerichtTransferieren strArtAuswertung
    
    SysCmd acSysCmdSetStatus, "Bericht wurde erstellt"
    
    DoCmd.Hourglass False

    Exit Sub
Exit Sub

AuswertungNachZeitraum:
    MsgBox Err.Number & " " & Err.Description
    DoCmd.Hourglass False
End Sub

Public Sub BerichtTransferieren(strArtAuswertung As String)
    Dim strNameStoredProc As String, rstBericht As ADODB.Recordset
   
    Select Case strArtAuswertung
        Case "EEGStammdaten"
            strNameStoredProc = "bi.gpEEGStammdatenNew @Benutzer = '" & cu.Benutzer & "'"
        Case "KWKVertraege"
            strNameStoredProc = "bi.gpKWKVertraegeNew @Benutzer = '" & cu.Benutzer & "'"
        Case "MaLoMeLoStruktur"
            strNameStoredProc = "bi.gpMaLoMeLoStrukturNew @Benutzer = '" & cu.Benutzer & "'"
        Case "DVBestandStichtag"
            strNameStoredProc = "bi.gpDVBestandStichtag"
        Case "DVBestandStichtagKopier"
            strNameStoredProc = "bi.gpDVBestandStichtagKopier"
        Case "Anlagenbestand"
            strNameStoredProc = "bi.gpDVBestandStichtag"
    End Select
    
    SysCmd acSysCmdSetStatus, "BerichtTransferieren: Exec " & strNameStoredProc
   
    Set rstBericht = RstC("EXEC " & strNameStoredProc)
    
    'MsgBox "Starte - Exec " & strNameStoredProc
    SysCmd acSysCmdSetStatus, "Starte - ExportRSToExcel "
    
    ExportRSToExcel rstBericht, True
End Sub

