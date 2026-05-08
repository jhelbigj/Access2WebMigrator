Attribute VB_Name = "basExcelTools"
' Module     : basExcelTools
' Description:
' Procedures : ExcelZellenFarbig(ByRef rng As Excel.Range, Optional strValue = "")
'              ExcelFormatierungAllgemein(ByRef objWS As Excel.Worksheet)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Sub ExcelZellenFarbig(ByRef rng As Excel.Range, Optional strValue = "")
    ' Comments:
    ' Params  : rng
    '           strValue
    ' Modified:

    On Error GoTo PROC_ERR

    Dim c As Excel.Range

    For Each c In rng
        If LCase(c.value) = LCase(strValue) Then
            c.Interior.color = vbRed
        End If
    Next c

    Set c = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basExcelTools.ExcelZellenFarbig"
    Resume PROC_EXIT

End Sub

Public Sub ExcelFormatierungAllgemein(ByRef objWs As Excel.Worksheet)
    ' Comments:
    ' Params  : objWS
    ' Modified:

    On Error GoTo PROC_ERR

    With objWs.Application.ActiveWindow
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
    End With

    objWs.Rows(1).AutoFilter
    objWs.Cells.EntireColumn.AutoFit

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basExcelTools.ExcelFormatierungAllgemein"
    Resume PROC_EXIT

End Sub

