Attribute VB_Name = "modTable2ArraysADO"
' Module     : modTable2ArraysADO
' Description:
' Procedures : Table2ArrayADO_Aufruf()
'              Table2ArrayADO(strTable As String) As Variant
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit
Option Base 0

'Table2ArrayADO
Public Sub Table2ArrayADO_Aufruf()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim varArrTemp As Variant

    varArrTemp = Table2ArrayADO("Artikel")

    Dim lngNumRows As Long
    Dim intLngNumCols As Integer
    Dim lngI As Long
    Dim lngJ As Long

    lngNumRows = UBound(varArrTemp, 1)
    intLngNumCols = UBound(varArrTemp, 2)

    For lngI = 0 To lngNumRows
        For lngJ = 0 To intLngNumCols
            Debug.Print varArrTemp(lngI, lngJ)
        Next lngJ
    Next lngI

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "modTable2ArraysADO.Table2ArrayADO_Aufruf"
    Resume PROC_EXIT

End Sub

Function Table2ArrayADO(strTable As String) As Variant
    ' Comments:
    ' Params  : strTable
    ' Returns : Variant
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngI&
    Dim lngJ&
    Dim lngNumRows As Long
    Dim intLngNumCols As Integer
    Dim rstRs As New ADODB.Recordset
    Dim varArrTemp As Variant

    rstRs.ActiveConnection = CurrentProject.Connection
    rstRs.Open "Select * From [" & strTable & "]"
    varArrTemp = rstRs.GetRows

    rstRs.Close
    Set rstRs = Nothing

    Table2ArrayADO = varArrTemp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "modTable2ArraysADO.Table2ArrayADO"
    Resume PROC_EXIT

End Function

