Attribute VB_Name = "basBenutzerdaten"
' Module     : basBenutzerdaten
' Description:
' Procedures : cu(Optional strKID As String) As clsBenutzerverwaltung
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mB As clsBenutzerverwaltung

Public Function cu(Optional strKID As String) As clsBenutzerverwaltung
    ' Comments:
    ' Params  : strKID
    ' Returns : clsBenutzerverwaltung
    ' Modified:

    On Error GoTo PROC_ERR

    If Not mB Is Nothing Then
        Set cu = mB
        Exit Function
    End If

    If strKID = "" Then
        strKID = GetUserName
    End If

    Select Case strKID
        Case "Bodo", "Grein", "BG", "grein"
            strKID = "BGreiner"
        Case "Peter Urbanczik"
            strKID = "PUrbanczik"
    End Select

    Set mB = New clsBenutzerverwaltung
    mB.BenutzerLaden strKID
    Set cu = mB

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basBenutzerdaten.cu"
    Resume PROC_EXIT

End Function

