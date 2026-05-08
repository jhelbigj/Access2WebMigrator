Attribute VB_Name = "basArbeitsvorratTests"
' Module     : basArbeitsvorratTests
' Description:
' Procedures : Test_IDArbeitsvorratStatus_1()
'              Test_IDArbeitsvorratStatus_5()
'              TestDivers()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Sub Test_IDArbeitsvorratStatus_1()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim AV As clsArbeitsvorrat

    TempVars!IDArbeitsvorratStatus = 1
    TempVars!IDArbeitsvorrat = Null

    Set AV = New clsArbeitsvorrat

    AV.IDAO = 0
    AV.IDVS = 0
    AV.IDAnl = 0
    AV.IDTA = 0
    AV.IDGP = 0
    AV.IDAO = 20
    AV.IDVS = 30
    AV.DatensatzTrefferlisteSelektiert = True
    AV.IDArtDatenuebernahme = geArtDatenuebernahme.Neue_VS_Anlegen
    Debug.Print AV.Gueltigkeit
    AV.MoveNext
    AV.Dump

    AV.MovePrevious
    AV.Dump

    AV.IDGP = 200
    Debug.Print AV.Gueltigkeit
    AV.ObjekteAnlegen
    AV.ArbeitsvorratUpdateStatus
    AV.RecordsetRequery blnMitAnzahlDatensaetzeErmitteln:=True
    AV.Dump

    Set AV = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basArbeitsvorratTests.Test_IDArbeitsvorratStatus_1"
    Resume PROC_EXIT

End Sub

Public Sub Test_IDArbeitsvorratStatus_5()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim AV As clsArbeitsvorrat

    TempVars!IDArbeitsvorratStatus = 5
    TempVars!IDArbeitsvorrat = Null

    Set AV = New clsArbeitsvorrat
    AV.IDArbeitsvorratStatusNeu = 1
    AV.Dump

    AV.MoveNext
    AV.Dump

    AV.MovePrevious
    AV.Dump

    AV.ArbeitsvorratUpdateStatus
    AV.RecordsetRequery blnMitAnzahlDatensaetzeErmitteln:=True
    AV.Dump

    Set AV = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basArbeitsvorratTests.Test_IDArbeitsvorratStatus_5"
    Resume PROC_EXIT

End Sub

Public Sub TestDivers()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basArbeitsvorratTests.TestDivers"
    Resume PROC_EXIT

End Sub

