Attribute VB_Name = "modDictionary"
' Module     : modDictionary
' Description:
' Procedures : Test_1()
'              Test_2()
'              Test_3()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Sub Test_1()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngI&
    Dim dct As New clsDictionary

    With dct
        .Add "test123", "123"
        .Add "test456", "456"
        .Add "test789", "789"
        .Dump
        Debug.Print .count
        Debug.Print .value("test456")
        Debug.Print .ValueAt(2) 'Index ab "0"!
        .Remove ("test456")
        Debug.Print .count
        Debug.Print String$(50, "-")
    End With

    Dim varArrKeys As Variant
    varArrKeys = dct.AllValues
    For lngI& = 0 To UBound(varArrKeys)
        Debug.Print varArrKeys(lngI&)
    Next lngI&
    Debug.Print String$(50, "-")

    Set dct = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "modDictionary.Test_1"
    Resume PROC_EXIT

End Sub

Sub Test_2()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim dct As New clsDictionary

    dct.ItemsFromTable "Artikel", "Artikelname", "Einzelpreis"
    dct.Dump

    Set dct = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "modDictionary.Test_2"
    Resume PROC_EXIT

End Sub

Sub Test_3()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngI&
    Dim dct As New clsDictionary

    With dct

        .Add "test456", "456"
        .Add "test789", "789"
        '    .Dump
        Debug.Print .count

        Debug.Print .ValueAt(2) 'Index ab "0"!
        .Remove ("test456")
        Debug.Print .count
        Debug.Print String$(50, "-")
    End With

    Dim varArrKeys As Variant
    varArrKeys = dct.AllValues
    For lngI& = 0 To UBound(varArrKeys)
        Debug.Print varArrKeys(lngI&)
    Next lngI&
    Debug.Print String$(50, "-")

    Set dct = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "modDictionary.Test_3"
    Resume PROC_EXIT

End Sub

'Public Type Person
'    Vorname As String
'    Nachname As String
'End Type

