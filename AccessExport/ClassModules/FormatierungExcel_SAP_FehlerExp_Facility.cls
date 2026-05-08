VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormatierungExcel_SAP_FehlerExp_Facility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : FormatierungExcel_SAP_FehlerExp_Facility
' Description:
' Procedures : IFormatierungExcel_Formatieren(objWS As Excel.Worksheet)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Implements IFormatierungExcel

Private mRng As Excel.Range

Private Sub IFormatierungExcel_Formatieren(objWs As Excel.Worksheet)
    ' Comments:
    ' Params  : objWS
    ' Modified:

    On Error GoTo PROC_ERR

    Dim lngLetzteZeile As Long

    objWs.Activate

    ExcelFormatierungAllgemein objWs

    '    lngLetzteZeile = objExcel.Worksheets(1).Cells.Find(What:="*", After:=[A1], SearchDirection:=xlPrevious).Row
    lngLetzteZeile = objWs.Cells.SpecialCells(xlCellTypeLastCell).row

    If lngLetzteZeile = 1 Then
        objWs.Range("A2").value = "Keine fehlerhaften Daten vorhanden"
        Exit Sub
    End If

    'QMCOD
    Set mRng = objWs.Range("E2:E" & lngLetzteZeile)
    ExcelZellenFarbig mRng

    'PVA_AUESE
    Set mRng = objWs.Range("H2:H" & lngLetzteZeile)
    ExcelZellenFarbig mRng

    'FWGFR
    Set mRng = objWs.Range("J2:J" & lngLetzteZeile)
    ExcelZellenFarbig mRng

    'QMCOD bekannt
    Set mRng = objWs.Range("F2:F" & lngLetzteZeile)
    ExcelZellenFarbig mRng, "falsch"

    'PVA_AUESE bekannt
    Set mRng = objWs.Range("I2:I" & lngLetzteZeile)
    ExcelZellenFarbig mRng, "falsch"

    'DTIBS gefüllt
    Set mRng = objWs.Range("P2:P" & lngLetzteZeile)
    ExcelZellenFarbig mRng, "falsch"

    Set mRng = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

