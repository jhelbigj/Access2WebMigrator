Attribute VB_Name = "mdlTemporaereDatensatzgruppe"
' Module     : mdlTemporaereDatensatzgruppe
' Description:
' Procedures : NamenEinlesen() As ADODB.Recordset
'              Test_NameEinlesen()
'              Test_XMLExport()
'              NamenSortieren()
'              NamenFiltern()
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Function NamenEinlesen() As ADODB.Recordset
    ' Comments:
    ' Params  :
    ' Returns : ADODB.Recordset
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Dim strPerson As String
    Set Rst = New ADODB.Recordset
    Rst.LockType = adLockOptimistic
    With Rst
        Rst.Fields.Append "Vorname", adLongVarWChar, 255
        Rst.Fields.Append "Nachname", adLongVarWChar, 255
    End With
    Rst.Open
    Open CurrentProject.Path & "\Personen.txt" For Input As #1
    Do While Not EOF(1)
        Line Input #1, strPerson
        Rst.AddNew
        Rst!Vorname = Split(strPerson, vbTab)(0)
        Rst!Nachname = Split(strPerson, vbTab)(1)
        Rst.Update
    Loop
    Rst.UpdateBatch
    Rst.MoveFirst
    Close #1
    Set NamenEinlesen = Rst

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlTemporaereDatensatzgruppe.NamenEinlesen"
    Resume PROC_EXIT

End Function

Public Sub Test_NameEinlesen()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Set Rst = NamenEinlesen
    Do While Not Rst.EOF
        Debug.Print Rst!Vorname, Rst!Nachname
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlTemporaereDatensatzgruppe.Test_NameEinlesen"
    Resume PROC_EXIT

End Sub

Public Sub Test_XMLExport()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    NamenEinlesen.Save CurrentProject.Path & "\Namen.xml", adPersistXML

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlTemporaereDatensatzgruppe.Test_XMLExport"
    Resume PROC_EXIT

End Sub

Public Sub NamenSortieren()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Set Rst = NamenEinlesen
    Rst.Sort = "Nachname"
    Do While Not Rst.EOF
        Debug.Print Rst!Vorname, Rst!Nachname
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlTemporaereDatensatzgruppe.NamenSortieren"
    Resume PROC_EXIT

End Sub

Public Sub NamenFiltern()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As ADODB.Recordset
    Set Rst = NamenEinlesen
    Rst.Filter = "Vorname = 'André' AND Nachname = 'Minhorst'"
    Do While Not Rst.EOF
        Debug.Print Rst!Vorname, Rst!Nachname
        Rst.MoveNext
    Loop

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlTemporaereDatensatzgruppe.NamenFiltern"
    Resume PROC_EXIT

End Sub

