VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormatierungExcel_SAP_ImportierteMeldungsnummern"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : FormatierungExcel_SAP_ImportierteMeldungsnummern
' Description:
' Procedures : IFormatierungExcel_Formatieren(objWS As Excel.Worksheet)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Implements IFormatierungExcel

Private Sub IFormatierungExcel_Formatieren(objWs As Excel.Worksheet)
    ' Comments:
    ' Params  : objWS
    ' Modified:

    On Error GoTo PROC_ERR

    With objWs
        .Rows(1).AutoFilter

        'nochmal Spaltenbreiten anpassen, sind nach dem AutoFilter verändert
        .Cells.Select
        .Cells.EntireColumn.AutoFit
        .Cells(1, 1).Select
    End With

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

