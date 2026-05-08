VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormatierungExcel_SAP_FehlendeMeldungsnummern"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : FormatierungExcel_SAP_FehlendeMeldungsnummern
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

    objWs.Columns("C:C").HorizontalAlignment = xlCenter
    objWs.Columns("D:D").HorizontalAlignment = xlCenter
    objWs.Columns("E:E").HorizontalAlignment = xlCenter
    objWs.Columns("F:F").HorizontalAlignment = xlCenter
    objWs.Columns("G:G").HorizontalAlignment = xlCenter
    objWs.Columns("H:H").HorizontalAlignment = xlCenter
    objWs.Columns("I:I").HorizontalAlignment = xlCenter
    objWs.Columns("J:J").HorizontalAlignment = xlCenter

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

