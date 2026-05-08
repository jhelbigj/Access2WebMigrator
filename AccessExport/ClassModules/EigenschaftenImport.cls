VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EigenschaftenImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : EigenschaftenImport
' Description:
' Procedures : SetEigenschaft(strEigenschaft As String, strWert As Variant)
'              GetEigenschaft(strEigenschaft As String) As Variant
'              DeleteEigenschaft(strEigenschaft As String)
'              CountEigenschaften()
'              DeleteEigenschaften()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public colEigenschaften As VBA.Collection

Public Sub SetEigenschaft(strEigenschaft As String, strWert As Variant)
    ' Comments:
    ' Params  : strEigenschaft
    '           strWert
    ' Modified:

    If colEigenschaften Is Nothing Then
        Set colEigenschaften = New VBA.Collection
    End If

    On Error Resume Next

    'Eigenschaft hinzufügen

    colEigenschaften.Add strWert, strEigenschaft
    '    Debug.Print colEigenschaften.Item(strEigenschaft)

    'Eigenschaft ist bereits vorhanden
    If Err.Number = 457 Then

        'Element löschen ...
        colEigenschaften.Remove (strEigenschaft)

        '... und neu hinzufügen
        colEigenschaften.Add strWert, strEigenschaft
    End If
End Sub

Public Function GetEigenschaft(strEigenschaft As String) As Variant
    ' Comments:
    ' Params  : strEigenschaft
    ' Returns : Variant
    ' Modified:

    On Error Resume Next

    'Eigenschaft ermitteln
    GetEigenschaft = colEigenschaften.Item(strEigenschaft)

End Function

Public Sub DeleteEigenschaft(strEigenschaft As String)
    ' Comments:
    ' Params  : strEigenschaft
    ' Modified:

    On Error Resume Next

    colEigenschaften.Remove strEigenschaft

End Sub

Public Function CountEigenschaften()
    ' Comments:
    ' Params  :
    ' Returns :
    ' Modified:

    On Error Resume Next

    CountEigenschaften = colEigenschaften.count

    If Err = 91 Then
        CountEigenschaften = 0
    End If

End Function

Public Sub DeleteEigenschaften()
    ' Comments:
    ' Params  :
    ' Modified:

    'zum Zurücksetzen

    On Error GoTo PROC_ERR

    Set colEigenschaften = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

