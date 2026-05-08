Attribute VB_Name = "basToolsReporting"
' Module     : basToolsReporting
' Description:
' Procedures : AuswertungReporting() As gtypErgebnisseSapAuswertung
'              PfadeBGSpeichern()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit
'basWaitForProcess

Public Function AuswertungReporting() As gtypErgebnisseSapAuswertung
    ' Comments:
    ' Params  :
    ' Returns : gtypErgebnisseSapAuswertung
    ' Modified:

    On Error GoTo PROC_ERR

    Dim tmpE As gtypErgebnisseSapAuswertung
    Dim Rst As ADODB.Recordset
    Dim lngBenutzerID As Long

    '    On Error GoTo AuswertungReporting_Err

    Set Rst = RstC("rep.gpZahlenAuswertungAnzeigen")

    If CLng(Rst.RecordCount) > 0 Then

        tmpE.AnzDsEdbGegenTechnStamm = Nz(Rst!AnzDsEdbGegenTechnStamm)
        tmpE.AnzDsEdbGegenEinspeisercube = Nz(Rst!AnzDsEdbGegenEinspeisercube)
        tmpE.AnzDsTechnStammGegenEdb = Nz(Rst!AnzDsTechnStammGegenEdb)
        tmpE.AnzDsEinspeisercubeGegenEdb = Nz(Rst!AnzDsEinspeisercubeGegenEdb)

        tmpE.AnzNichtGefTechnStammGegenEdb = Nz(Rst!AnzNichtGefTechnStammGegenEdb)
        tmpE.AnzNichtGefEinspeisercubeGegenEdb = Nz(Rst!AnzNichtGefEinspeisercubeGegenEdb)
        tmpE.AnzNichtGefEdbGegenTechnStamm = Nz(Rst!AnzNichtGefEdbGegenTechnStamm)
        tmpE.AnzNichtGefEdbGegenEinspeisercube = Nz(Rst!AnzNichtGefEdbGegenEinspeisercube)

        tmpE.AnzGefEdbGegenTechnStamm = Nz(Rst!AnzGefEdbGegenTechnStamm)
        tmpE.AnzGefEdbGegenEinspeisercube = Nz(Rst!AnzGefEdbGegenEinspeisercube)
        tmpE.AnzGefTechnStammGegenEdb = Nz(Rst!AnzGefTechnStammGegenEdb)
        tmpE.AnzGefEinspeisercubeGegenEdb = Nz(Rst!AnzGefEinspeisercubeGegenEdb)

    End If

    Rst.Close
    Set Rst = Nothing

    'Diverse andere Infos
    lngBenutzerID = cu.IDBenutzer
    tmpE.Stichtag = OptionLesen("Stichtag", lngBenutzerID)
    tmpE.von = OptionLesen("DatAb", lngBenutzerID)
    tmpE.bis = OptionLesen("DatBis", lngBenutzerID)
    tmpE.ISUDatei = OptionLesen("ISUDatei", lngBenutzerID)
    tmpE.BWDatei = OptionLesen("BWDatei", lngBenutzerID)

    AuswertungReporting = tmpE

    Exit Function

AuswertungReporting_Err:
    MsgBox Err.Number & " " & Err.Description

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsReporting.AuswertungReporting"
    Resume PROC_EXIT

End Function

Public Sub PfadeBGSpeichern()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    OptionSpeichern "EnBWExcelvorlage", "D:\WWN\Einspeiser_Datenaustausch\SSIS_Vorlagen\Vorlage_EnBW_Test.xltx", 2
    OptionSpeichern "PfadDateienEnBWDatenaustausch", "D:\WWN\Einspeiser_Datenaustausch\", 2
    OptionSpeichern "PfadDateienEnBWDatenaustauschArchiv", "D:\WWN\Einspeiser_Datenaustausch\SSIS_Archiv\", 2

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basToolsReporting.PfadeBGSpeichern"
    Resume PROC_EXIT

End Sub

