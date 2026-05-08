VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormatierungExcel_SAP_FehlerExp_Connobj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : FormatierungExcel_SAP_FehlerExp_Connobj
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

    Dim lngLetzteZeile As Long
    Dim rng As Excel.Range

    objWs.Activate

    '    objExcel.Worksheets(1).Name = cName
    ExcelFormatierungAllgemein objWs

    '    lngLetzteZeile = objExcel.Worksheets(1).Cells.Find(What:="*", After:=[A1], SearchDirection:=xlPrevious).Row
    lngLetzteZeile = objWs.Cells.SpecialCells(xlCellTypeLastCell).row

    If lngLetzteZeile = 1 Then
        objWs.Range("A2").value = "Keine fehlerhaften Daten vorhanden"
        Exit Sub
    End If

    Set rng = objWs.Range("A2:F" & lngLetzteZeile)
    ExcelZellenFarbig rng

    Set rng = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

