VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSapImportExcelNachSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Module     : clsSapImportExcelNachSQL
' Description:
' Procedures : Class_Terminate()
'              TransferExcelZuSQLServer_Initialize()
'              TransferAnlagenschluessel_Initialize()
'              TransferRIQMEL20_Initialize()
'              Initialize()
'              TransferAnlagenschluessel()
'              TransferRIQMEL20()
'              AnlagenschluesselTransferInStagingtabelle()
'              AnlagenschluesselInsert()
'              RIQMEL20TransferInStagingtabelle()
'              RIQMEL20Insert()
'              SQLStringErstellenNachPosRst(strParamname As String, intPosition As Integer, Optional intErsteGefuellteSpalte As Integer = 0)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Private mcnn As ADODB.Connection
Private mCmd As ADODB.Command
Private mstrSQL As String
Private mRst As ADODB.Recordset

Private mstrExcelmappeSapDatentransfer As String

Private Sub Class_Terminate()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Set mCmd = Nothing

    mcnn.Close
    Set mcnn = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub TransferExcelZuSQLServer_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mstrExcelmappeSapDatentransfer = CurrentProject.Path & "\" & "SapDatentransfer.xlsx"
    Initialize

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub TransferAnlagenschluessel_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mstrExcelmappeSapDatentransfer = OptionLesen("PfadSapExcelmappeAnlagenschluessel", cu.IDBenutzer)
    Initialize

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub TransferRIQMEL20_Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mstrExcelmappeSapDatentransfer = OptionLesen("PfadSapExcelmappeRIQMEL20", cu.IDBenutzer)
    Initialize

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub Initialize()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Set mcnn = New ADODB.Connection
    mcnn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & mstrExcelmappeSapDatentransfer & ";Extended Properties=""Excel 12.0 Xml"""

    Set mCmd = New ADODB.Command
    mCmd.ActiveConnection = mcnn

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub TransferAnlagenschluessel()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute "DELETE FROM sap.AnlagenschluesselStaging"
    AnlagenschluesselTransferInStagingtabelle
    AnlagenschluesselInsert

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Public Sub TransferRIQMEL20()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Funktion nicht mehr umgesetzt", vbInformation

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub AnlagenschluesselTransferInStagingtabelle()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    mCmd.CommandText = "SELECT * FROM [PV_AnlSchl$]"

    If Not mRst Is Nothing Then
        Set mRst = Nothing
    End If
    Set mRst = mCmd.Execute

    Do While Not mRst.EOF

        mstrSQL = "sap.gpAnlagenschluesselStaging_Insert"

        SQLStringErstellenNachPosRst "Anlage", 1, 1
        SQLStringErstellenNachPosRst "VerbStelle", 2, 1
        SQLStringErstellenNachPosRst "MeLobezeichnung", 3, 1
        SQLStringErstellenNachPosRst "Anlageschl", 4, 1
        SQLStringErstellenNachPosRst "AbrKl", 5, 1
        SQLStringErstellenNachPosRst "Spannungsebene", 6, 1
        SQLStringErstellenNachPosRst "AnlArt", 7, 1
        SQLStringErstellenNachPosRst "Tariftyp", 8, 1
        SQLStringErstellenNachPosRst "Inbetriebn", 9, 1

        objConn.Execute mstrSQL

        mRst.MoveNext
    Loop

    mRst.Close
    Set mRst = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub AnlagenschluesselInsert()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    objConn.Execute "sap.gpAnlagenschluessel_Insert"

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub RIQMEL20TransferInStagingtabelle()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Funktion nicht mehr umgesetzt", vbInformation

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub RIQMEL20Insert()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    MsgBox "Funktion nicht mehr umgesetzt", vbInformation

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

Private Sub SQLStringErstellenNachPosRst(strParamname As String, intPosition As Integer, Optional intErsteGefuellteSpalte As Integer = 0)
    ' Comments:
    ' Params  : strParamname
    '           intPosition
    '           intErsteGefuellteSpalte
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strValue As String

    'Hochkomma im Wert durch doppeltes Hochkomma ersetzen
    strValue = Replace(Nz(mRst.Fields(intPosition)), "'", "''")

    If intPosition <> intErsteGefuellteSpalte Then
        mstrSQL = mstrSQL & ", @" & strParamname & " = '" & strValue & "'"
    Else
        mstrSQL = mstrSQL & " @" & strParamname & " = '" & strValue & "'"
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Err.Raise Err.Number

End Sub

