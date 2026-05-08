Attribute VB_Name = "basOfficeTools"
' Module     : basOfficeTools
' Description:
' Procedures : IsOfficeAppRunning(ByVal strOfficeApp As String) As Boolean
'              GetOfficeApp(ByVal strOfficeApp As String) As Object
'              ExportRSToExcel_Aufruf(Optional strSQL As String, Optional Rst As ADODB.Recordset, Optional Formatierung As IFormatierungExcel)
'              ListenSap(artListen As geArtSapListen)
'              ListenSapKriterien() As String
'              WorkbookSAPListenErstellen(Optional blnExcelVisible As Boolean = True)
'              ExportRSToExcelSAP(objExcelSheet As Excel.Worksheet, ByVal objRS As ADODB.Recordset)
'              ExportRSToExcel(ByVal objRS As Object, ByVal bolFieldNames As Boolean, Optional blnFormatieren As Boolean) As Excel.Application
'              AuslesenDB_Beispielaufruf()
'              AuslesenDB(strPfad As String, strAbfrage As String)
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Private mObjExcel As Excel.Application
Private mObjWb As Excel.Workbook
Private mListenart As geArtSapListen

'* OF01 ****************************************************
'Description:  Überprüfung, ob eine der Office-Anwendungen gerade läuft
'Parameters:   strOfficeApp
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       Boolean
'* OF01 ****************************************************
Public Function IsOfficeAppRunning(ByVal strOfficeApp As String) As Boolean
    ' Comments:
    ' Params  : strOfficeApp
    ' Returns : Boolean
    ' Modified:

    Dim lngHandle As Long
    Dim strClassName As String

    On Error GoTo IsOfficeAppRunning_Error

    Select Case LCase$(strOfficeApp)

        Case "excel"
            strClassName = "XLMain"

        Case "word"
            strClassName = "OpusApp"

        Case "access"
            strClassName = "OMain"

        Case "powerpoint"
            strClassName = "PP9FrameClass"

        Case "outlook"
            strClassName = "rctl_renwnd32"

        Case "frontpage"
            strClassName = "FrontPageExplorerWindow40"

        Case Else
            strClassName = ""

    End Select

    If strOfficeApp <> "" Then
        lngHandle = FindWindow(strClassName, vbNullString)

        If lngHandle <> 0 Then
            IsOfficeAppRunning = True
        End If

    End If

IsOfficeAppRunning_Exit:
    Exit Function

IsOfficeAppRunning_Error:
    On Error GoTo 0

End Function

'* OF02 ****************************************************
'Description:  Erzeugt ein Office-Anwendungsobjekt in Abhänigkeit
'              auf eine bereits geöffnete Office-Anwendung
'Parameters:   strOfficeApp
'API-Calls:
'References:
'Functions:
'Classes:
'Types:
'Enums:
'Constants:
'Return:       Object
'* OF02 ****************************************************
Public Function GetOfficeApp(ByVal strOfficeApp As String) As Object
    ' Comments:
    ' Params  : strOfficeApp
    ' Returns : Object
    ' Modified:

    'Usage:  Dim objExcel As Excel.Application
    '        Set objExcel = GetOfficeApp("excel")

    On Error Resume Next

    If IsOfficeAppRunning(strOfficeApp) Then

        Set GetOfficeApp = GetObject(, strOfficeApp & ".Application")

    Else

        Set GetOfficeApp = CreateObject(strOfficeApp & ".Application")

    End If

End Function

Public Sub ExportRSToExcel_Aufruf(Optional strSQL As String, Optional Rst As ADODB.Recordset, Optional Formatierung As IFormatierungExcel)
    ' Comments:
    ' Params  : strSQL
    '           Rst
    '           Formatierung
    ' Modified:

    On Error GoTo PROC_ERR

    If strSQL = "" And Rst Is Nothing Then
        MsgBox "Ungültiger Aufruf dieser Prozedur (ExportRSToExcel_Aufruf)"
        Exit Sub
    End If

    If Rst Is Nothing Then
        Set Rst = objConn.Execute(strSQL)
    End If

    If CLng(Rst.RecordCount) > 0 Then
        If Formatierung Is Nothing Then
            ExportRSToExcel Rst, True
        Else
            Set mObjExcel = ExportRSToExcel(Rst, True, True)
            Formatierung.Formatieren mObjExcel
        End If

        Rst.Close
        Set Rst = Nothing
        Set mObjExcel = Nothing

    Else
        MsgBox "Es sind keine Daten für diese Auswahl vorhanden", vbInformation, "Keine Anzeige möglich"
    End If

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.ExportRSToExcel_Aufruf"
    Resume PROC_EXIT

End Sub

Sub ListenSap(artListen As geArtSapListen)
    ' Comments:
    ' Params  : artListen
    ' Modified:

    On Error GoTo PROC_ERR

    mListenart = artListen

    Dim strCmd As String
    Dim Rst As ADODB.Recordset
    Dim objWs As Excel.Worksheet
    Dim Formatierung As IFormatierungExcel

    WorkbookSAPListenErstellen

    strCmd = "sapG.gpConnobj_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_connobj")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Connobj
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpPremises_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_premises")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Premises
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpFacility_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_facility")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Facility
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpTech_Facility_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_tech_facility")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Tech_Facility
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpPartner_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_partner")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Partner
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpContr_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_contract")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Contract
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpModule_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_module")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Module
    Formatierung.Formatieren objWs

    strCmd = "sapG.gpInverter_GetAll " & ListenSapKriterien

    Set Rst = objConn.Execute(strCmd)
    Set objWs = mObjWb.Worksheets("exp_inverter")
    ExportRSToExcelSAP objWs, Rst
    Set Formatierung = New FormatierungExcel_SAP_FehlerExp_Inverter
    Formatierung.Formatieren objWs

    mObjWb.Worksheets("exp_connobj").Activate

    Rst.Close
    Set Rst = Nothing

    'die Anzeigeaktualisierung einschalten
    mObjExcel.ScreenUpdating = True
    'Tastatur- und Mauseingaben wieder zulassen
    mObjExcel.Interactive = True
    mObjExcel.Visible = True
    Set mObjExcel = Nothing
    Set mObjWb = Nothing
    Set objWs = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.ListenSap"
    Resume PROC_EXIT

End Sub

Public Function ListenSapKriterien() As String
    ' Comments:
    ' Params  :
    ' Returns : String
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strTmp As String

    Select Case mListenart
        Case geArtSapListen.Fehlerliste
            strTmp = "@ImArbeitsvorratEnthalten = 1, @Fehlermeldung = 1, @aktiv = 1"
        Case geArtSapListen.AlleDaten
            strTmp = "@ImArbeitsvorratEnthalten = 1, @aktiv = 1"
        Case geArtSapListen.AlleDatenInaktiv
            strTmp = "@aktiv = 0"
    End Select

    ListenSapKriterien = strTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.ListenSapKriterien"
    Resume PROC_EXIT

End Function

Public Sub WorkbookSAPListenErstellen(Optional blnExcelVisible As Boolean = True)
    ' Comments:
    ' Params  : blnExcelVisible
    ' Modified:

    'Neues Excel-Objekt erstellen

    On Error GoTo PROC_ERR

    Set mObjExcel = GetOfficeApp("Excel")

    'Sichtbar machen und Tastatur, sowie Mauseingaben
    'blockieren
    mObjExcel.Visible = blnExcelVisible
    mObjExcel.Interactive = False

    'die Anzeigeaktualisierung unterdrücken
    mObjExcel.ScreenUpdating = False

    'Ein neues Arbeitsblatt erzeugen
    Set mObjWb = mObjExcel.Workbooks.Add
    mObjWb.Worksheets.Add count:=7
    With mObjWb
        .Worksheets(1).Name = "exp_connobj"
        .Worksheets(2).Name = "exp_premises"
        .Worksheets(3).Name = "exp_facility"
        .Worksheets(4).Name = "exp_tech_facility"
        .Worksheets(5).Name = "exp_partner"
        .Worksheets(6).Name = "exp_contract"
        .Worksheets(7).Name = "exp_module"
        .Worksheets(8).Name = "exp_inverter"
    End With

    'Den alten Berechnungsmodus speichern
    'und temporär auf manuell setzen
    '        intExcelCalcMode = objExcel.Calculation
    mObjExcel.Calculation = xlCalculationManual

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.WorkbookSAPListenErstellen"
    Resume PROC_EXIT

End Sub

Public Sub ExportRSToExcelSAP(objExcelSheet As Excel.Worksheet, ByVal objRS As ADODB.Recordset)
    ' Comments:
    ' Params  : objExcelSheet
    '           objRS
    ' Modified:

    Dim intI As Integer

    On Error GoTo ExportRSToExcelSAP_Error

    'Sind Feldnamen gewünscht, diese in die erste Zeile
    'schreiben

    For intI = 0 To objRS.Fields.count - 1
        objExcelSheet.Cells(1, intI + 1).value = objRS.Fields(intI).Name
    Next

    'und fett formatieren
    objExcelSheet.Range(objExcelSheet.Cells(1, 1), objExcelSheet.Cells(1, intI)).Font.Bold = True

    'Das Recordset einlesen
    objExcelSheet.Range("A2").CopyFromRecordset objRS

    Exit Sub

ExportRSToExcelSAP_Error:
    MsgBox Err.Number & " " & Err.Description
End Sub

Public Function ExportRSToExcel(ByVal objRS As Object, ByVal bolFieldNames As Boolean, Optional blnFormatieren As Boolean) As Excel.Application
    ' Comments:
    ' Params  : objRS
    '           bolFieldNames
    '           blnFormatieren
    ' Returns : Excel.Application
    ' Modified:

    Dim objExcel As Excel.Application
    Dim objExcelSheet As Excel.Worksheet
    Dim intExcelCalcMode As Integer
    Dim intI As Integer

    On Error GoTo ExportRSToExcel_Error

    'Neues Excel-Objekt erstellen
    Set objExcel = GetOfficeApp("Excel")

    'Sichtbar machen und Tastatur, sowie Mauseingaben
    'blockieren
    objExcel.Visible = True
    objExcel.Interactive = False

    'Ein neues Arbeitsblatt erzeugen
    objExcel.Workbooks.Add

    'Den alten Berechnungsmodus speichern
    'und temporär auf manuell setzen
    intExcelCalcMode = objExcel.Calculation
    objExcel.Calculation = xlCalculationManual

    'Eine Referenz auf das neu erzeugte Blatt setzen
    Set objExcelSheet = objExcel.ActiveWorkbook.Sheets(1)

    'Sind Feldnamen gewünscht, diese in die erste Zeile
    'schreiben
    If bolFieldNames = True Then

        For intI = 0 To objRS.Fields.count - 1
            objExcelSheet.Cells(1, intI + 1).value = objRS.Fields(intI).Name
        Next

        'und fett formatieren
        objExcelSheet.Range(objExcelSheet.Cells(1, 1), objExcelSheet.Cells(1, intI)).Font.Bold = True

        'die Anzeigeaktualisierung unterdrücken
        objExcel.ScreenUpdating = False

        'Das Recordset einlesen
        objExcelSheet.Range("A2").CopyFromRecordset objRS

    Else

        'die Anzeigeaktualisierung unterdrücken
        objExcel.ScreenUpdating = False

        'Das Recordset einlesen
        objExcelSheet.Range("A1").CopyFromRecordset objRS

    End If

    'die Anzeigeaktualisierung einschalten
    objExcel.ScreenUpdating = True

    'Den alten Berechnungsmodus reaktivieren
    objExcel.Calculation = intExcelCalcMode

    'Tastatur- und Mauseingaben wieder zulassen
    objExcel.Interactive = True

    'Zeilenbreiten anpassen (BG)
    objExcel.Cells.Select
    objExcel.Cells.EntireColumn.AutoFit
    objExcel.Range("A1").Select
    objExcel.WindowState = xlMaximized

    'Objektreferenzen zerstören
    Set objExcelSheet = Nothing

    If blnFormatieren = True Then
        Set ExportRSToExcel = objExcel
    Else
        Set objExcel = Nothing
    End If

    Exit Function

ExportRSToExcel_Error:
    MsgBox Err.Number & " " & Err.Description
End Function

Public Sub AuslesenDB_Beispielaufruf()
    ' Comments:
    ' Params  :
    ' Modified:

    On Error GoTo PROC_ERR

    Dim strPfad As String
    Dim strAbfrage As String

    strPfad = CurrentProject.Path & "\Nordwind.mdb"
    strAbfrage = "select * from Artikel"

    AuslesenDB strPfad, strAbfrage

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.AuslesenDB_Beispielaufruf"
    Resume PROC_EXIT

End Sub

Public Sub AuslesenDB(strPfad As String, strAbfrage As String)
    ' Comments:
    ' Params  : strPfad
    '           strAbfrage
    ' Modified:

    On Error GoTo PROC_ERR

    Dim cnn As ADODB.Connection
    Dim Rst As ADODB.Recordset

    Set cnn = New ADODB.Connection
    cnn.Provider = "Microsoft.Jet.OLEDB.4.0"
    cnn.Open strPfad

    Set Rst = New ADODB.Recordset
    Rst.Open strAbfrage, cnn

    Do While Not Rst.EOF
        Debug.Print Rst.Fields(0).Name & " " & Rst.Fields(0).value
        Debug.Print Rst.Fields(1).Name & " " & Rst.Fields(1).value
        Debug.Print Rst.Fields(2).Name & " " & Rst.Fields(2).value
        Debug.Print Rst.Fields(3).Name & " " & Rst.Fields(3).value
        Rst.MoveNext
    Loop

    Rst.Close
    Set Rst = Nothing

    cnn.Close
    Set cnn = Nothing

PROC_EXIT:
    Exit Sub

PROC_ERR:
    MsgBox Err.Description, vbCritical, "basOfficeTools.AuslesenDB"
    Resume PROC_EXIT

End Sub

