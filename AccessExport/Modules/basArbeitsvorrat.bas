Attribute VB_Name = "basArbeitsvorrat"
' Module     : basArbeitsvorrat
' Description:
' Procedures : SingletonArbeitsvorrat() As clsArbeitsvorrat
'              Anlage_TechnAnlage_GP_Uebernehmen(lngIDAnl As Long, lngIDTA As Long, lngIDGP As Long)
'              IDGPEintragenSAP_Ident_AO(lngIDGPIdentifiziert As Long)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public gAv As clsArbeitsvorrat
Public gOpt As clsDictionary

Public Function SingletonArbeitsvorrat() As clsArbeitsvorrat
    ' Comments:
    ' Params  :
    ' Returns : clsArbeitsvorrat
    ' Modified:

    On Error GoTo PROC_ERR

    If gAv Is Nothing Then
        Set gAv = New clsArbeitsvorrat
    End If

    Set SingletonArbeitsvorrat = gAv

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basArbeitsvorrat.SingletonArbeitsvorrat"
    Resume PROC_EXIT

End Function

Public Sub Anlage_TechnAnlage_GP_Uebernehmen(lngIDAnl As Long, lngIDTA As Long, lngIDGP As Long)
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

    With gAv
        .IDAnl = lngIDAnl
        .IDTA = lngIDTA
        .IDGP = lngIDGP
    End With

    Form_SAP_Ident_AO.SchaltflaechenAktivieren
    Form_SAP_Ident_AO.AnzeigeAktualisieren

    DoEvents

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.Anlage_TechnAnlage_GP_Uebernehmen"
    Resume PROC_EXIT

End Sub

Public Sub IDGPEintragenSAP_Ident_AO(lngIDGPIdentifiziert As Long)
    ' Comments:
    ' Params  : lngIDGPIdentifiziert
    ' Modified:

    On Error GoTo PROC_ERR

    If lngIDGPIdentifiziert <> 0 Then
        gAv.IDGP = lngIDGPIdentifiziert
        DoEvents
    End If

    Form_SAP_Ident_AO!cmdGPZurMeldung.ForeColor = 0 'schwarz
    Form_SAP_Ident_AO.AnzeigeAktualisieren

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsFrm2.IDGPEintragenSAP_Ident_AO"
    Resume PROC_EXIT

End Sub

