VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormatierungExcel_SAP_FehlerExp_Contract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : FormatierungExcel_SAP_FehlerExp_Contract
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
    Dim c As Excel.Range
    Dim rng As Excel.Range

    objWs.Activate

    ExcelFormatierungAllgemein objWs

    '    lngLetzteZeile = objExcel.Worksheets(1).Cells.Find(What:="*", After:=[A1], SearchDirection:=xlPrevious).Row
    lngLetzteZeile = objWs.Cells.SpecialCells(xlCellTypeLastCell).row

    If lngLetzteZeile = 1 Then
        objWs.Range("A2").value = "Keine fehlerhaften Daten vorhanden"
        Exit Sub
    End If

    'PARNR und BANK_NAME
    Set rng = objWs.Range("D2:E" & lngLetzteZeile)
    ExcelZellenFarbig rng

    'TAXFLAG
    Set rng = objWs.Range("K2:K" & lngLetzteZeile)
    ExcelZellenFarbig rng

    'EZFLV
    Set rng = objWs.Range("N2:N" & lngLetzteZeile)
    ExcelZellenFarbig rng

    'PRODUCT_ID und VGKAT_EEG
    Set rng = objWs.Range("Q2:R" & lngLetzteZeile)
    ExcelZellenFarbig rng

    'ungültige Einträge wie z.B. "wird gesendet" in ASO_NR;
    'beim Daten bereinigen wird "ASO-" vorn weggeschnitten, daher darauf keine Prüfung mehr hier
    Set rng = objWs.Range("O2:O" & lngLetzteZeile)

    For Each c In rng
        If IsNumeric(Left(c.value, 1)) = False And c.value <> "" Then
            c.Interior.color = RGB(0, 0, 0)
            c.Font.color = RGB(255, 0, 0)
        End If
    Next c

    'Prüfung auf numerische Werte in PRODUCT_ID und VGKAT_EEG
    Set rng = objWs.Range("Q2:R" & lngLetzteZeile)
    For Each c In rng
        If IsNumeric(Left(c.value, 1)) = True Then
            c.Interior.color = vbRed
        End If
    Next c

    'DTIBS aus exp_module gefüllt; wird benötigt für datU2
    Set rng = objWs.Range("S2:S" & lngLetzteZeile)
    ExcelZellenFarbig rng, "falsch"

    'Bankdaten_Fehlerhaft auswerten; wo ein X steht, die drei links davon stehenden Spalten färben
    Set rng = objWs.Range("I2:I" & lngLetzteZeile)
    For Each c In rng
        If c.value = "X" Then
            c.Offset(0, -3).Interior.color = vbRed
            c.Offset(0, -2).Interior.color = vbRed
            c.Offset(0, -1).Interior.color = vbRed
        End If
    Next c

    'TAXNUMBER_Fehlt auswerten; wo ein X steht, die Spalte TAXNUMBER markieren
    Set rng = objWs.Range("M2:M" & lngLetzteZeile)
    For Each c In rng
        If c.value = "X" Then
            c.Offset(0, -1).Interior.color = vbRed
        End If
    Next c

    'ASO_NR_Fehlt auswerten; wo ein X steht, die Spalte ASO_NR färben
    Set rng = objWs.Range("P2:P" & lngLetzteZeile)
    For Each c In rng
        If c.value = "X" Then
            c.Offset(0, -1).Interior.color = vbRed
        End If
    Next c

    With objWs
        .Range("I1").EntireColumn.Delete
        .Range("L1").EntireColumn.Delete
        .Range("N1").EntireColumn.Delete
    End With

    Set rng = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

