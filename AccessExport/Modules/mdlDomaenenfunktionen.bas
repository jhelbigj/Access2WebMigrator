Attribute VB_Name = "mdlDomaenenfunktionen"
' Module     : mdlDomaenenfunktionen
' Description:
' Procedures : SQLLookup(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
'              SQLCount(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
'              Test_SPLookup()
'              SPLookup(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

'###amv20131025_215200###

Public Function SQLLookup(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
    ' Comments:
    ' Params  : strFeld
    '           strTabelle
    '           strKriterium
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim Rst As DAO.Recordset
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    strSQL = "SELECT " & strTabelle & "." & strFeld & " FROM " & strTabelle
    If Len(strKriterium) > 0 Then
        strSQL = strSQL & " WHERE " & strKriterium
    End If
    With qdf
        .Connect = Standardverbindungszeichenfolge
        .sql = strSQL
        Set Rst = qdf.OpenRecordset
        If Not Rst.EOF Then
            SQLLookup = Rst.Fields(0)
        Else
            SQLLookup = Null
        End If
    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlDomaenenfunktionen.SQLLookup"
    Resume PROC_EXIT

End Function

Public Function SQLCount(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
    ' Comments:
    ' Params  : strFeld
    '           strTabelle
    '           strKriterium
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strSQL As String
    Dim dbsDb As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim Rst As DAO.Recordset
    Set dbsDb = CurrentDb
    Set qdf = dbsDb.CreateQueryDef("")
    strSQL = "SELECT Count(" & strTabelle & "." & strFeld & ") FROM " & strTabelle
    If Len(strKriterium) > 0 Then
        strSQL = strSQL & " WHERE " & strKriterium
    End If
    With qdf
        .Connect = Standardverbindungszeichenfolge
        .sql = strSQL
        Set Rst = qdf.OpenRecordset
        If Not Rst.EOF Then
            SQLCount = Rst.Fields(0)
        Else
            SQLCount = Null
        End If
    End With

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlDomaenenfunktionen.SQLCount"
    Resume PROC_EXIT

End Function

Public Sub Test_SPLookup()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Debug.Print SPLookup("Warengruppe", "tblWarengruppen", "WarengruppeID = 1")
    Debug.Print SPLookup("Warengruppe", "tblWarengruppen")

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlDomaenenfunktionen.Test_SPLookup"
    Resume PROC_EXIT

End Sub

Public Function SPLookup(strFeld As String, strTabelle As String, Optional strKriterium As String) As Variant
    ' Comments:
    ' Params  : strFeld
    '           strTabelle
    '           strKriterium
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim Rst As DAO.Recordset
    If Not Len(strKriterium) = 0 Then
        Set Rst = SPRecordsetMitParameter("EXEC pSQLLookup", Standardverbindungszeichenfolge, strFeld, "dbo", strTabelle, strKriterium)
    Else
        Set Rst = SPRecordsetMitParameter("EXEC pSQLLookup", Standardverbindungszeichenfolge, strFeld, "dbo", strTabelle)
    End If
    SPLookup = Rst.Fields(0)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "mdlDomaenenfunktionen.SPLookup"
    Resume PROC_EXIT

End Function

