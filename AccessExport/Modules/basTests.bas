Attribute VB_Name = "basTests"
' Module     : basTests
' Description:
' Procedures : TestDictionary()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Sub TestDictionary()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dic As clsDictionary
    Dim varAllValues As Variant
    Dim varValue As Variant

    Set dic = New clsDictionary

    dic.Add "IDTA", 20
    dic.Add "EinheitMaStRNummer", "45983"

    varAllValues = dic.AllValues

    For Each varValue In varAllValues
        Debug.Print varValue
    Next

    dic.Dump
    Set dic = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basTests.TestDictionary"
    Resume PROC_EXIT

End Sub

