Attribute VB_Name = "basSapImportTools"
' Module     : basSapImportTools
' Description:
' Procedures : ScanneCsvFiles()
'              Filescan(strStartverzeichnis As String, Optional blnBisherigeEintraegeLoeschen As Boolean = True)
'              SapImporteDiverseInfosErmitteln()
'              Test()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mstrVerzeichnisImportdateien As String
Private mstrVerzeichnisArchivdateien As String
Public gMFso As FileSystemObject

Public Sub SapImporteDiverseInfosErmitteln()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim rstDivInfos As ADODB.Recordset

    Set rstDivInfos = RstC("EXEC sap.gpSapImporteDiverseInfos")
    SetVar "Dateiname", Nz(rstDivInfos!Dateiname)
    SetVar "DatumLetzterImport", Nz(rstDivInfos!DatumLetzterImport)
    SetVar "DateienUnvollstaendig", Nz(rstDivInfos!DateienUnvollstaendig)
    SetVar "Fehlermeldung", Nz(rstDivInfos!Fehlermeldung)

    rstDivInfos.Close
    Set rstDivInfos = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basSapImportTools.SapImporteDiverseInfosErmitteln"
    Resume PROC_EXIT

End Sub

Public Sub Test()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim verz As Scripting.Folder
    Dim file As Scripting.file

    Set gMFso = New FileSystemObject

    Set verz = gMFso.GetFolder("D:\OneDrive - Greiner Datenbanken\WWN\CSVFiles\Tmp")

    For Each file In verz.Files
        If InStr(file.Name, "Textfiles") <> 0 Then
            file.Name = Replace(file.Name, "Textfiles", "")
        End If
    Next

    Set gMFso = Nothing
    Set file = Nothing
    Set verz = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basSapImportTools.Test"
    Resume PROC_EXIT

End Sub

